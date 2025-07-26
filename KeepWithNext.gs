/*
  by Ophir Lifshitz
  Updated: Jan 27, 2023, May 11, 2023, Jul 23, 2023, Sep 3, 2023, Nov 10, 2023, Mar 8, 2024, Jul 26, 2025
  
  Thanks to: Cody Voight, Rahul Keyal, Ani Perumalla

  Sets "Keep with next" and "Keep lines together" on all non-empty paragraphs and disables
  it on all empty paragraphs.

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
  let skipped = false;
  let minFileSize = 15000;
  while (files.hasNext()){
    let file = files.next();

    // basic heuristic to skip non-packets sometimes stored in same folder
    // but see https://minkowski.space/quizbowl/manuals/style/packet.html#folder
    if (file.getSize() >= minFileSize) {
      queue.push(file);
    }
    else {
      skipped = true;
    }
  }

  // 3. Prompt for confirmation
  let ui = DocumentApp.getUi();
  let alertResponse = ui.alert(
    'Confirm files to process',
    'Are you sure you want to process all of the following files?\n\n' +
    queue.map((f, i) => (i + 1) + '.\t' + f.getName()).join('\n') +
    '\n\nIt may take around a minute to run.' +
    (skipped) ? `\n\nNote: Skipping documents under ${minFileSize} file size.` : '',
    ui.ButtonSet.YES_NO);
  
  // 4. Process files if user confirms
  let results = [];
  if (alertResponse == ui.Button.YES) {
    for (let file of queue) {
      console.log('Processing file:', file.getName());
      let result = processDoc(file.getId());
      console.log(result);
      results.push(result);
    }
  }
  ui.alert(
    'Processing completed. Changed “Keep with next” for:\n\n' +
    results.map((r, i) => `${i + 1}. ${queue[i].getName()}:\t${msg(r)}`).join('\n')
  );
}
function msg(r) {
  if ('true' in r)
    return `${r[true].length} empty paragraphs and ${r[false].length} non-empty paragraphs`;
  else if ('msg' in r)
    return r[msg];
}

function processDoc(docId) {
  // Note: Need to click Services in left panel and add Google Docs API or else `Docs` is undefined.
  let doc = Docs.Documents.get(docId);
  let elements = doc.body.content;

  // Array of style-change requests, will be batch executed at the end
  let requests = [];
  let changeCounts = {true: [], false: []}; // For logging only
  let foundTossupsPara = false;
  for (let i = 0; i < elements.length; i ++) {
    let element = elements[i];

    if (element.paragraph) {
      let isEmpty = (
        element.paragraph.elements.length === 1 &&
        element.paragraph.elements[0].textRun.content === '\n'
      );
      let isTossupsPara = (
        'textRun' in element.paragraph.elements[0] &&
        element.paragraph.elements[0].textRun.content.trim() === 'Tossups'
      );
      if (isTossupsPara) {
        foundTossupsPara = true;
      }
      // If paragraph is empty,     keepWithNext should be false
      // If paragraph is not empty, keepWithNext should be true
      let keepWithNextExpectedToBe = isEmpty ? false : true; // Easier to read

      // Compare expected value to current value
      if (element.paragraph.paragraphStyle.keepLinesTogether !== keepWithNextExpectedToBe) {
        changeCounts[isEmpty].push(i);

        // Form a style-change request object
        let request = {
          "updateParagraphStyle": {
            "paragraphStyle": {
              "keepWithNext":      keepWithNextExpectedToBe,
              "keepLinesTogether": keepWithNextExpectedToBe,
            },
            "fields": "keepWithNext,keepLinesTogether",
            "range": {
              "startIndex": element.startIndex,
              "endIndex":   element.endIndex,
            }
          }
        }
        requests.push(request);
      }
    }
  }
  if (!foundTossupsPara) {
    return {msg: `Skipped the document "${doc.title}". Did not find a paragraph containing only the word "Tossups".`}
  }
  if (requests.length > 0) {
    Docs.Documents.batchUpdate({ 'requests': requests }, docId);
  }

  return changeCounts;
}
