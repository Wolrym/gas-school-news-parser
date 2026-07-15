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

function processConfiguration(data) {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();

  const startDate = data.startDate;
  const endDate = data.endDate;

  console.log("Timeframe: " + (data.timeframe || 'custom'));
  console.log("Start date: " + startDate);
  console.log("End date: " + endDate);
}