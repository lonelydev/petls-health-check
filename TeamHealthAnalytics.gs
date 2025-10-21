/**
 * Google Apps Script for the 5D Health Check (PETALS Score)
 * * This script automates the weekly calculation of the PETALS score (Productivity,
 * Enjoyment, Teamwork, Learning, Serenity) from a raw data sheet, logs the history,
 * and generates two charts for visualization.
 */

// --- CONFIGURATION CONSTANTS ---
const CONSTANTS = {
  RAW_DATA_SHEET_NAME: 'Responses', // Assuming the sheet containing raw responses is named this way
  HISTORY_SHEET_NAME: 'PETALSHistory',
  // Column Indices (0-indexed from the raw data sheet)
  // Assuming the order is: P, E, T, L, S, [Other Cols], Timestamp
  COL_PRODUCTIVITY: 0,
  COL_ENJOYMENT: 1,
  COL_TEAMWORK: 2,
  COL_LEARNING: 3,
  COL_SERENITY: 4,
  COL_TIMESTAMP: 5, 
  PETALS_DIMENSIONS: ['P', 'E', 'T', 'L', 'S'],
  // Column indices for the History Sheet (must match history headers)
  HISTORY_HEADERS: ['Week ending on', 'P', 'E', 'T', 'L', 'S', 'Score'],
  HISTORY_COL_DATE: 0,
  HISTORY_COL_SCORE: 6,
};

/**
 * Creates a custom menu in the spreadsheet for easy script execution.
 */
function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('PETALS Analysis')
      .addItem('Run Weekly Health Check', 'calculateWeeklyPetalsScore')
      .addToUi();
}

/**
 * Gets or creates the PETALS Score History sheet and ensures headers are set.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} The history sheet object.
 */
function getPetalsScoreHistorySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let historySheet = ss.getSheetByName(CONSTANTS.HISTORY_SHEET_NAME);
  
  if (!historySheet) {
    historySheet = ss.insertSheet(CONSTANTS.HISTORY_SHEET_NAME);
    Logger.log('Created new sheet: %s', CONSTANTS.HISTORY_SHEET_NAME);
  }
  
  // Ensure headers are present
  const lastRow = historySheet.getLastRow();
  if (lastRow === 0 || historySheet.getRange(1, 1, 1, CONSTANTS.HISTORY_HEADERS.length).getValues()[0].join(',') !== CONSTANTS.HISTORY_HEADERS.join(',')) {
    historySheet.getRange(1, 1, 1, CONSTANTS.HISTORY_HEADERS.length).setValues([CONSTANTS.HISTORY_HEADERS]);
    historySheet.setFrozenRows(1);
    Logger.log('Set headers for history sheet.');
  }
  
  return historySheet;
}

/**
 * Calculates the PETALS score for a given week and logs it to the history sheet.
 * The user is prompted to select the week-ending date.
 */
function calculateWeeklyPetalsScore() {
  const ui = SpreadsheetApp.getUi();
  let weekEndingDate;

  // 1. Prompt user to choose how to determine the week ending date.
  const alertResponse = ui.alert(
    'Choose Date Method',
    'Click "Yes" to analyze the most recent full week (ending last Friday).\n\nClick "No" to enter a custom week-ending date.',
    ui.ButtonSet.YES_NO_CANCEL
  );

  if (alertResponse === ui.Button.YES) {
    // User chose to calculate the most recent Friday.
    const today = new Date();
    const dayOfWeek = today.getDay(); // 0=Sun, 1=Mon, ..., 5=Fri, 6=Sat
    let daysToSubtract = 0;
    
    // This logic finds the Friday of the current week (if run on Fri/Sat)
    // or the Friday of the previous week (if run Sun-Thu).
    if (dayOfWeek >= 5) { // It's Friday or Saturday
        daysToSubtract = dayOfWeek - 5; // On Fri, subtract 0 days. On Sat, subtract 1 day.
    } else { // It's Sun, Mon, Tue, Wed, Thu
        daysToSubtract = dayOfWeek + 2; // On Sun, subtract 2 days. On Mon, 3 days...
    }
    
    const fridayDate = new Date(today);
    fridayDate.setDate(today.getDate() - daysToSubtract);
    weekEndingDate = fridayDate;

  } else if (alertResponse === ui.Button.NO) {
    // User chose to enter a custom date.
    const dateInput = ui.prompt(
      'Enter Custom Date',
      'Please enter the week-ending date (must be a Friday) in YYYY-MM-DD format:',
      ui.ButtonSet.OK_CANCEL
    );

    if (dateInput.getSelectedButton() != ui.Button.OK || dateInput.getResponseText() === '') {
      ui.alert('Operation cancelled.');
      return;
    }

    const dateText = dateInput.getResponseText().trim();
    // Appending 'T00:00:00' makes the date parse as local time midnight, avoiding timezone issues.
    const potentialDate = new Date(dateText + 'T00:00:00');

    if (isNaN(potentialDate.getTime())) {
      ui.alert(`'${dateText}' is not a valid date. Please use YYYY-MM-DD format.`);
      return;
    }

    if (potentialDate.getDay() !== 5) { // 5 = Friday
      ui.alert('The selected date is not a Friday. Please choose a Friday to represent the week-ending date.');
      return;
    }
    weekEndingDate = potentialDate;

  } else {
    // User clicked Cancel or closed the dialog.
    return;
  }
  
  // Normalize the final date to be at midnight for accurate comparisons.
  weekEndingDate.setHours(0, 0, 0, 0);

  // --- The rest of the script continues with the selected weekEndingDate ---
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(CONSTANTS.RAW_DATA_SHEET_NAME);
  if (!rawSheet) {
    ui.alert(`Error: Cannot find sheet named "${CONSTANTS.RAW_DATA_SHEET_NAME}". Please check the sheet name.`);
    return;
  }
  
  const historySheet = getPetalsScoreHistorySheet();
  
  const historyValues = historySheet.getRange('A2:A').getValues();
  const dateExists = historyValues.some(row => 
    row[0] instanceof Date && row[0].getTime() === weekEndingDate.getTime()
  );

  if (dateExists) {
    ui.alert(`The PETALS score for the week ending ${weekEndingDate.toDateString()} has already been calculated and logged.`);
    return;
  }

  const weekStartingDate = new Date(weekEndingDate);
  weekStartingDate.setDate(weekEndingDate.getDate() - 4);
  weekStartingDate.setHours(0, 0, 0, 0);

  const range = rawSheet.getDataRange();
  const rawValues = rawSheet.getRange(2, 1, rawSheet.getLastRow() - 1, range.getLastColumn()).getValues();

  const weeklyData = rawValues.filter(row => {
    const timestamp = row[CONSTANTS.COL_TIMESTAMP];
    if (timestamp instanceof Date) {
      const submissionDate = new Date(timestamp.getFullYear(), timestamp.getMonth(), timestamp.getDate());
      return submissionDate.getTime() >= weekStartingDate.getTime() && 
             submissionDate.getTime() <= weekEndingDate.getTime();
    }
    return false;
  });

  if (weeklyData.length === 0) {
    ui.alert(`No responses found for the week from ${weekStartingDate.toDateString()} to ${weekEndingDate.toDateString()}.`);
    return;
  }

  let totalDimensionScores = new Array(CONSTANTS.PETALS_DIMENSIONS.length).fill(0);
  
  weeklyData.forEach(row => {
    for (let i = 0; i < CONSTANTS.PETALS_DIMENSIONS.length; i++) {
      const score = row[i];
      if (typeof score === 'number') {
        totalDimensionScores[i] += score;
      }
    }
  });

  const numSubmissions = weeklyData.length;
  const dimensionAverages = totalDimensionScores.map(total => total / numSubmissions);
  const overallPetalsScore = dimensionAverages.reduce((sum, avg) => sum + avg, 0) / CONSTANTS.PETALS_DIMENSIONS.length;

  const newHistoryRow = [
    weekEndingDate, 
    ...dimensionAverages, 
    overallPetalsScore
  ];

  historySheet.appendRow(newHistoryRow);
  Logger.log('Successfully logged PETALS score for week ending %s: %f', weekEndingDate.toDateString(), overallPetalsScore);
  
  createOrUpdateCharts(historySheet);
  
  ui.alert(`PETALS Analysis Complete for the week ending ${weekEndingDate.toDateString()}!\n\nOverall Score: ${overallPetalsScore.toFixed(2)}`);
}


/**
 * Creates or updates the two required charts on the history sheet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The history sheet.
 */
function createOrUpdateCharts(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return; // Need at least header and one data row

  // Remove all existing charts to prevent duplicates
  sheet.getCharts().forEach(chart => sheet.removeChart(chart));

  // --- Chart 1: Overall PETALS Score Over Time (Line Chart) ---
  // The range must be contiguous and include the domain (Date, Col A) and the series.
  // We use the full range and then hide the series we don't want to see.
  const fullHistoryRange = sheet.getRange(1, 1, lastRow, CONSTANTS.HISTORY_HEADERS.length);

  const scoreChartBuilder = sheet.newChart()
    .asLineChart()
    .addRange(fullHistoryRange)
    .setMergeStrategy(Charts.ChartMergeStrategy.MERGE_COLUMNS) // Treats first column as X-axis
    .setXAxisTitle('Week Ending Date')
    .setYAxisTitle('Average Score (1-5 Likert)')
    .setOption('title', 'Overall Weekly PETALS Score Trend')
    .setOption('hAxis', { format: 'MMM d', textStyle: {fontSize: 10} })
    .setOption('vAxis', { viewWindow: { min: 1, max: 5 }, gridlines: {count: 5} })
    .setOption('legend', {position: 'none'}) // Hiding legend as we only want one line visible
    // The series option plots all 6 data columns (P,E,T,L,S,Score), but we make the first 5 invisible.
    .setOption('series', {
      0: { color: 'transparent' }, // P
      1: { color: 'transparent' }, // E
      2: { color: 'transparent' }, // T
      3: { color: 'transparent' }, // L
      4: { color: 'transparent' }, // S
      5: { color: '#4285F4', lineWidth: 4, pointSize: 6 } // Score
    })
    .setOption('width', 600)
    .setOption('height', 400)
    .setOption('backgroundColor', '#f5f5f5')
    .setNumHeaders(1)
    .setPosition(2, CONSTANTS.HISTORY_HEADERS.length + 2, 0, 0);

  sheet.insertChart(scoreChartBuilder.build());


  // --- Chart 2: Individual Dimension Averages Over Time (Column Chart) ---
  const dimensionsDataRange = sheet.getRange(1, 1, lastRow, CONSTANTS.HISTORY_COL_SCORE);

  const dimensionsChart = sheet.newChart()
    .asColumnChart()
    .addRange(dimensionsDataRange)
    .setMergeStrategy(Charts.ChartMergeStrategy.MERGE_COLUMNS)
    .setOption('title', 'Weekly PETALS Dimension Breakdown (P, E, T, L, S)')
    .setOption('isStacked', false)
    .setOption('hAxis', { title: 'Week Ending Date', format: 'MMM d', textStyle: {fontSize: 10} })
    .setOption('vAxis', { title: 'Average Dimension Score (1-5 Likert)', viewWindow: { min: 1, max: 5 }, gridlines: {count: 5} })
    .setOption('legend', {position: 'top', alignment: 'start'})
    .setOption('width', 800)
    .setOption('height', 400)
    .setOption('backgroundColor', '#f5f5f5')
    .setNumHeaders(1)
    .setPosition(22, CONSTANTS.HISTORY_HEADERS.length + 2, 0, 0)
    .build();

  sheet.insertChart(dimensionsChart);
  
  Logger.log('Charts updated successfully with the correct methods.');
}

