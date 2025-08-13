const throttleUpdateNextReviewDate = throttle(updateNextReviewDate, 2000)
const throttleAddRowEffect = throttle(newRowAddedHandler, 2000)

function newRowAddedHandler(e) {
  const sheet = e.source.getActiveSheet();
  const tableData = sheet.getDataRange().getValues()
  const headers = tableData[0];
  const colStability = headers.indexOf('Stability') + 1;

  sheet.getRange(tableData.length - 1, colStability).setValue(CalculateInitStability(
    getFSRSConfigBySheet(sheet.getName())
  ));
}

function onNewRowAdded(e) {
  if (e.changeType === 'INSERT_ROW') {
    throttleAddRowEffect(e)
    Logger.log('New row added');
  }
}

function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  const tableData = sheet.getDataRange().getValues()
  const headers = tableData[0];
  const editedRange = e.range;
  const editedRow = editedRange.getRow();
  const cellColumnIndex = editedRange.getColumn()
  console.log('cellColumnIndex', cellColumnIndex - 1)
  console.log('selected header', headers[cellColumnIndex - 1])

  const colLastReviewed = headers.indexOf('Last Reviewed Date') + 1;
  const colStability = headers.indexOf('Stability') + 1;
  const colNextReviewDate = headers.indexOf('Next review date') + 1;
  const colDifficulty = headers.indexOf('Difficulty') + 1;

  // only calculates when last review date is changed
  if (cellColumnIndex !== colLastReviewed) {
    console.log('Not the Last Reviewed Date column, skipping');
    return;
  }
  
  const FSRS_CONFIG = getFSRSConfigBySheet(sheet.getName())
  const finishedUpdating = throttleUpdateNextReviewDate(e, headers, editedRow, colStability, colNextReviewDate, colDifficulty, colLastReviewed, FSRS_CONFIG.targetRetention)
  if (finishedUpdating && sheet.getName() === 'Algorithm questions') {
    const recalibratedData = getRecalibratedAttemptedQuestionsData(tableData, editedRow, ...Object.values(FSRS_CONFIG))
    console.log('recalibratedData', recalibratedData)
    recalibratedData.forEach(({ calcedNextReviewDate, newDifficulty, newStability }, index) => {
      if (index < 2 || index === editedRow) return;

      sheet.getRange(index, colNextReviewDate).setValue(calcedNextReviewDate);
      sheet.getRange(index, colStability).setValue(Math.floor(newStability));
      sheet.getRange(index, colDifficulty).setValue(Math.floor(newDifficulty));
    })
  }
}


// Thu Jun 12 2025 17:24:17 GMT+0700 (Indochina Time) / 2, 7, '2025-06-04', 3
/*
const result = calculateNewIndices(
    2,           // difficulty (1-3 scale: Easy=1, Medium=2, Hard=3)
    7,          // stability (in days)
    '2025-06-04', // last review date
    3           // last rating (1=again, 2=hard, 3=good, 4=easy)
);

console.log('Next review date:', result);
console.log('Next review date:', result.nextReviewDate);
console.log('New difficulty:', result.newDifficulty);
console.log('New stability:', result.newStability);
 */





