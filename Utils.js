function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0'); // Months are 0-based
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

// function getSheetNames() {
//   var ss = SpreadsheetApp.getActiveSpreadsheet();
//   var sheets = ss.getSheets();
//   var sheetNames = [];
//   for (var i = 0; i < sheets.length; i++) {
//     sheetNames.push(sheets[i].getName());
//   }
//   return sheetNames;
// }

function gradeToRatingConversion(grade) {
  let rating = null

  if (grade <= 3) {
    rating = 1
  } else if (grade <= 5) {
    rating = 2
  } else if (grade <= 7) {
    rating = 3
  } else {
    rating = 4
  }

  return rating
}

function throttle(handler, waitTimeMs) {
  const properties = PropertiesService.getScriptProperties();

  return function (...args) {
    const now = Date.now();
    const lastExecuted = parseInt(properties.getProperty('lastThrottleTime') || '0');

    if (now - lastExecuted > waitTimeMs) {
      properties.setProperty('lastThrottleTime', now.toString());
      console.log('Executing throttled function...');
      return handler.apply(this, args);
    } else {
      console.log(`Throttled: ${waitTimeMs - (now - lastExecuted)}ms remaining`);
      return null;
    }
  };
}

function getFSRSConfigBySheet(sheet) {
  
  const FSRS_CONFIG = {
    targetMasteryTime: 0, // days
    targetRetention: 0,
    totalQuestions: 0
  };

  switch (sheet) {
    case "Algorithm questions":
      FSRS_CONFIG.targetMasteryTime = 300
      FSRS_CONFIG.targetRetention = 0.85
      FSRS_CONFIG.totalQuestions = 150
      break;
    case "GFE - React questions":
      FSRS_CONFIG.targetMasteryTime = 60
      FSRS_CONFIG.targetRetention = 0.8
      FSRS_CONFIG.totalQuestions = 30
      break;
    default:
      break;
  }

  return FSRS_CONFIG
}

