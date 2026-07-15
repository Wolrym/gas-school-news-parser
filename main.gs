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

function processConfiguration(data) {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();

  const startDate = data.startDate;
  const endDate = data.endDate;

  console.log("Timeframe: " + (data.timeframe || 'custom'));
  console.log("Start date: " + startDate);
  console.log("End date: " + endDate);
}