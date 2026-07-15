/// <reference types="google-apps-script" />

function onOpen() {
  const ui = DocumentApp.getUi();
  ui.createMenu('School Parser')
    .addItem('Run News Import', 'fetchSchoolNews')
    .addToUi();
}

function isDocumentNotEmpty() {
  const body = DocumentApp.getActiveDocument().getBody();
  const numChildren = body.getNumChildren();
  
  if (numChildren > 1) return true;
  if (numChildren === 1) {
    const firstChild = body.getChild(0);
    if (firstChild.getType() === DocumentApp.ElementType.PARAGRAPH) {
      return firstChild.asParagraph().getText() !== "";
    }
    return true;
  }
  return false;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function fetchSchoolNews() {
  const ui = DocumentApp.getUi();

  if (isDocumentNotEmpty()) {
    const response = ui.alert(
      'Warning', 
      'The document is not empty. Do you want to clear it before importing?', 
      ui.ButtonSet.YES_NO
    );
    if (response === ui.Button.YES) {
      DocumentApp.getActiveDocument().getBody().clear();
    }
  }
  
  const htmlOutput = HtmlService.createTemplateFromFile('dialog')
    .evaluate()
    .setWidth(300)
    .setHeight(350)
    .setTitle('Choose Options');

  ui.showModalDialog(htmlOutput, 'Import Configuration');
}

const UK_MONTHS = {
  'січня': 0, 'лютого': 1, 'березня': 2, 'квітня': 3, 'травня': 4, 'червня': 5,
  'липня': 6, 'серпня': 7, 'вересня': 8, 'жовтня': 9, 'листопада': 10, 'грудня': 11
};

function parseUkrDate(text) {
  const parts = text.replace(/\s+/g, ' ').trim().split(',');
  if (parts.length < 2) return null;
  const left = parts[0].trim().split(' ');
  const year = parseInt(parts[1].trim(), 10);
  if (left.length < 2 || isNaN(year)) return null;
  const day = parseInt(left[0], 10);
  const month = UK_MONTHS[left[1].toLowerCase()];
  if (isNaN(day) || month === undefined) return null;
  return new Date(year, month, day);
}

function toISODate(d) {
  const y = d.getFullYear();
  const m = ('0' + (d.getMonth() + 1)).slice(-2);
  const day = ('0' + d.getDate()).slice(-2);
  return y + '-' + m + '-' + day;
}

const NEWS_BASE_URL = 'https://shkola-licej6.te.ua/news';

function fetchPageHTML(pageNum) {
  const url = pageNum === 1 ? NEWS_BASE_URL : NEWS_BASE_URL + '/page/' + pageNum;
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) return '';
  return response.getContentText();
}

const NO_IMAGE_URL = 'https://shkola-licej6.te.ua/img/no_image.jpg';

function parseNewsItems(html) {
  const $ = Cheerio.load(html);
  const items = [];
  $('article.post, div.post, div[id^="post-"]').each(function () {
    const $post = $(this);
    const imgSrc = $post.find('.thumb_post img').attr('src') || '';
    const dateText = $post.find('.date b').text().trim();
    const author = $post.find('.author').text().trim();
    const title = $post.find('.title_h1').text().trim() || $post.find('.more_link a').first().text().trim();
    const link = $post.find('.title_a').attr('href') || $post.find('.more_link a').first().attr('href') || '';
    let text = '';
    $post.find('.more_link p').first().contents().each(function () {
      if (this.type === 'text') text += $(this).text();
    });
    text = text.trim();
    const dateObj = parseUkrDate(dateText);
    if (!dateObj) return;
    items.push({
      title: title,
      dateText: dateText,
      dateObj: dateObj,
      author: author,
      imageUrl: imgSrc,
      hasImage: imgSrc !== '' && imgSrc.indexOf('no_image') === -1,
      link: link,
      text: text
    });
  });
  return items;
}

function getFullImageUrl(thumbUrl) {
  return thumbUrl.replace(/-120x100\.jpg$/, '.jpg').replace(/-120x100\.png$/, '.png');
}

function writeNewsItem(body, news, includeAuthor, includeNoImage) {
  const titlePar = body.appendParagraph(news.title);
  titlePar.setHeading(DocumentApp.ParagraphHeading.HEADING2);
  titlePar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  if (news.hasImage || includeNoImage) {
    const imgUrl = news.hasImage ? getFullImageUrl(news.imageUrl) : NO_IMAGE_URL;
    try {
      const imageResp = UrlFetchApp.fetch(imgUrl, { muteHttpExceptions: true });
      if (imageResp.getResponseCode() === 200) {
        const blob = imageResp.getBlob();
        const imgPar = body.appendParagraph('');
        imgPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        imgPar.addInlineImage(blob);
      }
    } catch (e) {}
  }

  const datePar = body.appendParagraph(news.dateText);
  datePar.setItalic(true);
  datePar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  if (includeAuthor && news.author) {
    const authorPar = body.appendParagraph('Автор: ' + news.author);
    authorPar.setItalic(true);
    authorPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }

  if (news.text) {
    body.appendParagraph(news.text);
  }

  body.appendParagraph('— — — — — — — — — — — — —').setAlignment(DocumentApp.HorizontalAlignment.CENTER);
}

const INCLUDE_AUTHOR = true;
const INCLUDE_NO_IMAGE = true;

function processConfiguration(data) {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();

  const startDate = new Date(data.startDate + 'T00:00:00');
  const endDate = new Date(data.endDate + 'T00:00:00');

  let pageNum = 1;
  let added = 0;

  while (true) {
    const html = fetchPageHTML(pageNum);
    if (!html) break;
    const news = parseNewsItems(html);
    if (news.length === 0) break;

    let tooOld = false;
    for (let i = 0; i < news.length; i++) {
      const item = news[i];
      if (item.dateObj < startDate) { tooOld = true; continue; }
      if (item.dateObj > endDate) continue;
      writeNewsItem(body, item, INCLUDE_AUTHOR, INCLUDE_NO_IMAGE);
      added++;
    }

    if (tooOld) break;
    pageNum++;
  }

  body.appendParagraph('Imported ' + added + ' news items.').setItalic(true);
}