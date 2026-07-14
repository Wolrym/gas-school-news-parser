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

function fetchSchoolNews() {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();
  const ui = DocumentApp.getUi();
  if (isDocumentNotEmpty()) {
    const responce = ui.alert("Warning", "The document contains data. Do you want to clear it?", ui.ButtonSet.YES_NO)
    if (responce == ui.Button.YES) {
      body.clear()
    }
  }
}