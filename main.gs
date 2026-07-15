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
    .setHeight(380)
    .setTitle('Choose Options');

  ui.showModalDialog(htmlOutput, 'Import Configuration');
}

const UK_MONTHS = {
  'січня': 0, 'лютого': 1, 'березня': 2, 'квітня': 3, 'травня': 4, 'червня': 5,
  'липня': 6, 'серпня': 7, 'вересня': 8, 'жовтня': 9, 'листопада': 10, 'грудня': 11
};

const UK_MONTHS_ARR = [
  'січня', 'лютого', 'березня', 'квітня', 'травня', 'червня',
  'липня', 'серпня', 'вересня', 'жовтня', 'листопада', 'грудня'
];

function formatUkrDate(d) {
  return d.getDate() + ' ' + UK_MONTHS_ARR[d.getMonth()] + ' ' + d.getFullYear();
}

function formatPeriod(startDate, endDate) {
  return formatUkrDate(startDate) + ' по ' + formatUkrDate(endDate);
}

function insertTitle(body, startDate, endDate) {
  const titleText = 'Публікації ТНВК №6 з ' + formatPeriod(startDate, endDate) + ' на сайті школи';
  let titlePar;

  if (
    body.getNumChildren() === 1 &&
    body.getChild(0).getType() === DocumentApp.ElementType.PARAGRAPH &&
    body.getChild(0).asParagraph().getText() === ''
  ) {
    titlePar = body.getChild(0).asParagraph();
    titlePar.setText(titleText);
  } else {
    titlePar = body.appendParagraph(titleText);
  }

  titlePar.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  titlePar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  titlePar.editAsText().setBold(true);

  body.appendParagraph('');
}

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
  $('div[id^="post-"]').each(function () {
    const $post = $(this);
    const imgSrc = $post.find('.thumb_post img').attr('src') || '';
    const dateText = $post.find('.date b').text().trim();
    const author = $post.find('.author').text().trim();
    const title = $post.find('.title_h1').text().trim() || $post.find('.more_link a').first().text().trim();
    const link = $post.find('.title_a').attr('href') || $post.find('.more_link a').first().attr('href') || '';

    const paragraphs = [];
    $post.find('.more_link p').each(function () {
      const $p = $(this).clone();
      $p.find('a.more-link').remove();
      $p.find('iframe').remove();
      let txt = $p.text().replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
      if (txt) paragraphs.push(txt);
    });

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
      paragraphs: paragraphs
    });
  });
  return items;
}

function getFullImageUrl(thumbUrl) {
  return thumbUrl.replace(/-\d+x\d+(\.\w+)$/, '$1');
}

function fitImageToPage(image, doc) {
  const body = doc.getBody();
  const maxWidth = body.getPageWidth() - body.getMarginLeft() - body.getMarginRight();

  const w = image.getWidth();
  const h = image.getHeight();
  if (!w || !h) return;

  if (w > maxWidth) {
    const ratio = maxWidth / w;
    image.setWidth(Math.round(w * ratio));
    image.setHeight(Math.round(h * ratio));
  }
}

function writeNewsItem(body, news, includeAuthor, includeNoImage) {
  const titlePar = body.appendParagraph(news.title);
  titlePar.setHeading(DocumentApp.ParagraphHeading.HEADING2);
  titlePar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  titlePar.editAsText().setBold(true);

  if (news.hasImage || includeNoImage) {
    const imgUrl = news.hasImage ? getFullImageUrl(news.imageUrl) : NO_IMAGE_URL;
    try {
      const imageResp = UrlFetchApp.fetch(imgUrl, { muteHttpExceptions: true });
      if (imageResp.getResponseCode() === 200) {
        const blob = imageResp.getBlob();
        const lower = imgUrl.toLowerCase();
        if (lower.indexOf('.png') !== -1) {
          blob.setContentType('image/png');
        } else if (lower.indexOf('.jpg') !== -1 || lower.indexOf('.jpeg') !== -1) {
          blob.setContentType('image/jpeg');
        }
        const imgPar = body.appendParagraph('');
        imgPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        const image = imgPar.appendInlineImage(blob);
        fitImageToPage(image, DocumentApp.getActiveDocument());
      }
    } catch (e) {}
  }

  const datePar = body.appendParagraph("\n" + news.dateText);
  datePar.setItalic(true);
  datePar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  datePar.editAsText().setBold(false);

  if (includeAuthor && news.author) {
    const authorPar = body.appendParagraph('Автор: ' + news.author);
    authorPar.setItalic(true);
    authorPar.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }

  for (let i = 0; i < news.paragraphs.length; i++) {
    body.appendParagraph("\n    " + news.paragraphs[i]).setItalic(false).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);;
  }

  body.appendParagraph('\n—————————————').setAlignment(DocumentApp.HorizontalAlignment.CENTER);
}

const INCLUDE_AUTHOR = true;
const INCLUDE_NO_IMAGE = true;

function processConfiguration(data) {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();

  const startDate = new Date(data.startDate + 'T00:00:00');
  const endDate = new Date(data.endDate + 'T00:00:00');

  insertTitle(body, startDate, endDate);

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

  console.log("Imported " + added + " news items.");
}