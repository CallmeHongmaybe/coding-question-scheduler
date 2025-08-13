/*
Accept 2 parameters: Target mastery time ( in days ) and number of rows
Calculate index and stability index for every difficulty

TODO: Convert this into a static class with static vars
 */

function updateNextReviewDate(e, headers, editedRow, colStability, colNextReviewDate, colDifficulty, colLastReviewed, targetRetention) {
  try {
    const sheet = e.source.getActiveSheet();

    const colGrade = headers.indexOf('Last assessment result') + 1;

    // ✅ FIXED - Proper getRange calls
    const lastReviewed = sheet.getRange(editedRow, colLastReviewed).getValue();
    const grade = sheet.getRange(editedRow, colGrade).getValue();
    const difficulty = sheet.getRange(editedRow, colDifficulty).getValue();
    const stability = parseInt(sheet.getRange(editedRow, colStability).getValue(), 10);

    console.log('Values:', { lastReviewed, grade, difficulty, stability });

    // If missing important fields, skip
    if (!lastReviewed || !grade || !difficulty || !stability) {
      console.log('Missing required fields, skipping');
      return;
    }

    const lastRating = gradeToRatingConversion(grade)
    const result = calculateNewIndices(difficulty, stability, formatDate(lastReviewed), lastRating, targetRetention);

    console.log('Calculated result:', result);

    // Write the results back to the sheet
    sheet.getRange(editedRow, colNextReviewDate).setValue(result.nextReviewDate);
    sheet.getRange(editedRow, colStability).setValue(Math.floor(result.newStability));
    sheet.getRange(editedRow, colDifficulty).setValue(Math.floor(result.newDifficulty));

    return true;
  } catch (error) {
    console.error('Error in updateNextReviewDate:', error);
    return false;
  }
}

function calculateNewIndices(difficulty, stability, lastReviewDate, lastRating, targetRetention, calcOpts = {
  nextReviewDate: true,
  newDifficulty: true,
  newStability: true
}) {
  // FSRS default parameters (w0 to w20)
  const newIndices = {
    nextReviewDate: null,
    newDifficulty: null,
    newStability: null
  }

  const w = [
    0.2172, 1.1771, 3.2602, 16.1507, 7.0114, 0.57, 2.0966, 0.0069,
    1.5261, 0.112, 1.0178, 1.849, 0.1133, 0.3127, 2.2934, 0.2191,
    3.0004, 0.7536, 0.3332, 0.1437, 0.2
  ];

  const currentDate = new Date();

  if (calcOpts.newDifficulty) {
    // Step 3: Update Difficulty (D')
    const newDifficulty = w[7] * w[4] + (1 - w[7]) * (difficulty - w[6] * (lastRating - 3));
    newIndices.newDifficulty = newDifficulty
  }

  // Step 4: Update Stability (S')
  // Base stability increment calculation

  if (calcOpts.newStability) {
    // Convert lastReviewDate to Date object if it's a string
    const lastReview = new Date(lastReviewDate);

    // Step 1: Calculate t (days since last review)
    const timeDiffMs = currentDate - lastReview;
    const daysSinceReview = Math.max(0, timeDiffMs / (1000 * 60 * 60 * 24));

    // Step 2: Calculate Retrievability (R)
    const actualDifficulty = newIndices.newDifficulty || difficulty // use either derived or already-calculated difficulty index param
    const retrievability = Math.pow(1 + daysSinceReview / (9 * stability), -1);
    let stabilityIncrement = Math.exp(w[8]) * (11 - actualDifficulty) * Math.pow(stability, -w[9]) *
      (Math.exp(w[10] * (1 - retrievability)) - 1) + 1;

    // Adjust for rating
    if (lastRating === 2) { // Hard
      stabilityIncrement *= w[15]; // w15 = 2.2934
    } else if (lastRating === 4) { // Easy
      stabilityIncrement *= w[16]; // w16 = 0.2191
    }
    // Good (rating = 3) uses base calculation without adjustment

    const newStability = stability * stabilityIncrement;
    newIndices.newStability = newStability
  }

  // Step 5: Calculate next interval (I)
  if (calcOpts.nextReviewDate) {
    const actualNewStability = newIndices.newStability || stability // use either derived or already-calculated stability index param
    let nextInterval = 9 * actualNewStability * (1 / targetRetention - 1);
    const nextReviewDate = new Date(currentDate);
    nextReviewDate.setDate(currentDate.getDate() + Math.floor(nextInterval));
    newIndices.nextReviewDate = nextReviewDate
  }

  return newIndices
}

function CalculateInitStability(targetMasteryTime, targetRetention, maxQuestionsSoFar, totalQuestions) {
  const masteryTimeRemaining = Math.trunc(targetMasteryTime * (maxQuestionsSoFar / totalQuestions))
  return (masteryTimeRemaining * targetRetention) / (9 * (1 - targetRetention)) 
}

/*
call stack:
- calc currentStability first using calcNewIndices
- pass currentStability to findStabilityForRetention 
 */

function findStabilityForRetention(masteryTimeRemaining, currentStability, lastAssessmentResult, targetRetention) {
  let low = lastAssessmentResult >= 5 ? currentStability : 1
  let high = lastAssessmentResult >= 5 ? masteryTimeRemaining : currentStability

  while (high - low > 0.01) {
    const stability = (low + high) / 2;
    const retention = Math.pow(1 + masteryTimeRemaining / (9 * stability), -1);

    if (retention < targetRetention) {
      low = stability;
    } else {
      high = stability;
    }
  }

  return (low + high) / 2;
}
// Estimate total questions based on current distribution
// Calculate dynamic stability for a question
function calculateDynamicStability(maxQuestionsSoFar, currentStability, lastAssessmentResult, targetMasteryTime, totalQuestions, targetRetention) {
  const masteryTimeRemaining = Math.trunc(targetMasteryTime * (maxQuestionsSoFar / totalQuestions))

  const finalStability = findStabilityForRetention(masteryTimeRemaining, currentStability, lastAssessmentResult, targetRetention)

  return Math.max(1, Math.round(finalStability)); // Minimum 1 day
}

// Recalibrate all existing questions
// create entries of [row, col] from tableData and zip it with the new stability index, difficulty index and. new review date 
function getRecalibratedAttemptedQuestionsData(tableData, editedRow, targetRetention, targetMasteryTime, totalQuestions) {
  const tableDataLength = tableData ? tableData.length : 0
  return tableData.map((row, rowIndex) => {
    if (rowIndex < 2 || rowIndex === editedRow) return row

    let [ question, leetcodeId, difficulty, lastReviewDate, lastAssessmentResult, prevRating, nextReviewDate, stability, ...rest] = row
    const gradeToRating = gradeToRatingConversion(lastAssessmentResult)
    const newStability = calculateDynamicStability(tableDataLength, stability, lastAssessmentResult, targetMasteryTime, totalQuestions, targetRetention);
    const { nextReviewDate: calcedNextReviewDate, newDifficulty } = calculateNewIndices(difficulty, newStability, lastReviewDate, gradeToRating, targetRetention, {
      nextReviewDate: true,
      newDifficulty: true,
      newStability: false
    })
    return { calcedNextReviewDate, newDifficulty, newStability };
  });
}

