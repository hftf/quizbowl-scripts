/*
  by Ophir Lifshitz
  Updated: Jan 29, 2025
  
  Finds pronunciation guides and sets consistent font style.

  Runs within a single active Google Doc and processes all Google Docs in the same folder.

  You will need to:
  1. Click Services in left panel and add Google Docs API.
  2. Re-focus the document to activate the confirm dialog.
*/

function main() {
  // 1. Get parent folder of current document
  let thisFileId = DocumentApp.getActiveDocument().getId();
  let thisFile = DriveApp.getFileById(thisFileId);
  let folderId = thisFile.getParents().next().getId(); // assumes 1 parent
  // Or manually specify folder with:
  // let folderId = '1abc...';
  let folder = DriveApp.getFolderById(folderId);

  // 2. Get all files in the parent folder
  let files = folder.getFiles();
  let queue = [];
  while (files.hasNext()){
    let file = files.next();

    // Naive heuristic to only operate on an actual packet
    if (file.getSize() > 15000) {
      queue.push(file);
    }
  }
  console.log(queue);

  // 3. Prompt for confirmation
  let ui = DocumentApp.getUi();
  let alertResponse = ui.alert(
    'Confirm files to process',
    'Are you sure you want to process all of the following files?\n\n' +
    queue.map((f, i) => (i + 1) + '.\t' + f.getName()).join('\n') +
    '\n\nIt may take around a minute to run.',
    ui.ButtonSet.YES_NO);
  
  // 4. Process files if user confirms
  let results = [];
  if (alertResponse == ui.Button.YES) {
    for (let file of queue) {
      console.log('Processing file:', file.getName());
      let result = processDoc(file.getId());
      results.push(result);
    }
    ui.alert(
      'Processing completed. Changed pronunciation guide style for files:\n\n' +
      results.map((r, i) => `${i + 1}. ${queue[i].getName()}`).join('\n')
    );
  }
}

const QUOTE_S = '“';
const QUOTE_E = '”';
const PG_BRACKET_S = '[(]' + QUOTE_S;
const PG_BRACKET_E = QUOTE_E + '[)]';
const PG_MIDDLE    = '[^)]+';

const PG_OR = QUOTE_E + ' or ' + QUOTE_S;
const PG_BRACKET_INSTRUCTION = '[[(]' +
                               '(emphasize|pause|read slowly)' +
                               '[^\\])]*' +
                               '[\\])]';

const PGB = PG_BRACKET_S + PG_MIDDLE + PG_BRACKET_E + '|' + PG_BRACKET_INSTRUCTION;

function processDoc(docId) {
  const doc = DocumentApp.openById(docId);
  const body = doc.getBody();
  let queue = [];
  let range = body.findText(PGB);
  while (range) {
    const start = range.getStartOffset();
    const end   = range.getEndOffsetInclusive();

    const element = range.getElement();
    const matchedText = element.getText().substring(start, end + 1);

    let match = { start, end, element, matchedText };
    queue.push(match);

    // Prepare next loop iteration
    range = body.findText(PGB, range);
  }

  let ui = DocumentApp.getUi();
  let alertResponse = ui.alert(
    'Confirm pronunciation guides in ' + doc.getName(),
    'Are you sure you want to change the styling of the following strings?\n\n' +
    queue.toSorted((a,b) => a.matchedText.localeCompare(b.matchedText))
      .map((f, i) => `${i + 1}.\t${f.matchedText}`).join('\n'),
    ui.ButtonSet.YES_NO);

  if (alertResponse == ui.Button.YES) {
    for (let match of queue) {
      match.element.setAttributes(
        match.start,
        match.end,
        {
          FOREGROUND_COLOR: "#666666",
          FONT_FAMILY: "Source Sans Pro"
        }
      );
    }
    ui.alert('Finished packet "' + doc.getName() + '".');
  }
}
