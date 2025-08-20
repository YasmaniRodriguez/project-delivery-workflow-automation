function onOpen() {
   var menu = SpreadsheetApp.getUi().createMenu("Project Delivery");
   menu.addItem("Load active sprint issues", "downloadActiveSprintIssues");
   menu.addToUi();
}

function getSettings(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('VARIABLES');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == key) {
      return data[i][1];
    }
  }
  return null;
}

const ID_BOARD = Number(getSettings("ID_BOARD"));
const USE_DAILY_TASK_STATUS_CHECK = getSettings("USE_DAILY_TASK_STATUS_CHECK");
const USE_DEFAULT_FILTERS = getSettings("USE_DEFAULT_FILTERS");
const LOAD_SUBTASKS = getSettings("LOAD_SUBTASKS");
const DEFAULT_COLOR = getSettings("DEFAULT_COLOR");
const HEADER_BACKGROUND_COLOR = getSettings("HEADER_BACKGROUND_COLOR");
const HEADER_TEXT_COLOR = getSettings("HEADER_TEXT_COLOR");
const TEST_CASE_DESIGN_ROW_COLOR = getSettings("TEST_CASE_DESIGN_ROW_COLOR");
const TEST_CASE_EXECUTION_ROW_COLOR = getSettings("TEST_CASE_EXECUTION_ROW_COLOR");
const QA_INTERNAL_TEST_EVIDENCE_ROW_COLOR = getSettings("QA_INTERNAL_TEST_EVIDENCE_ROW_COLOR");
const STORY_SUBTASK_ROW_COLOR = getSettings("STORY_SUBTASK_ROW_COLOR");
const IN_ANALYSIS_CELL_COLOR = getSettings("IN_ANALYSIS_CELL_COLOR");
const READY_FOR_DEV_CELL_COLOR = getSettings("READY_FOR_DEV_CELL_COLOR");
const ON_HOLD_CELL_COLOR = getSettings("ON_HOLD_CELL_COLOR");
const IN_PROGRESS_CELL_COLOR = getSettings("IN_PROGRESS_CELL_COLOR");
const IN_CODE_REVIEW_CELL_COLOR = getSettings("IN_CODE_REVIEW_CELL_COLOR");
const READY_FOR_QA_CELL_COLOR = getSettings("READY_FOR_QA_CELL_COLOR");
const IN_QA_CELL_COLOR = getSettings("IN_QA_CELL_COLOR");
const RESOLVED_CELL_COLOR = getSettings("RESOLVED_CELL_COLOR");
const TO_DEPLOY_CELL_COLOR = getSettings("TO_DEPLOY_CELL_COLOR");
const DONE_CELL_COLOR = getSettings("DONE_CELL_COLOR");
const DATES_BEFORE_TODAY_COLOR = getSettings("DATES_BEFORE_TODAY_COLOR");
const EDITED_CELL_COLOR = getSettings("EDITED_CELL_COLOR");
const TARGET_DATES_RANGE_COLOR = getSettings("TARGET_DATES_RANGE_COLOR");
const WEEKEND_DATES_RANGE_COLOR = getSettings("WEEKEND_DATES_RANGE_COLOR");

async function getBoardActiveSprint() {
  const url = `https://directa24.atlassian.net/rest/agile/1.0/board/${ID_BOARD}/sprint?state=active`;
  const options = {
    method: "get",
    headers: {
      Authorization: PropertiesService.getScriptProperties().getProperty('JIRA_API_TOKEN'),
    }
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() == "200") {
      const json = JSON.parse(response.getContentText());
      const jsonData = json.values.find((ele)=> ele.originBoardId === ID_BOARD)

      return jsonData;
    }
  } catch (error) {
    Logger.log(error);
  }
}

async function getSprintSheet() {
  const activeSprint = await getBoardActiveSprint();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(activeSprint.name);

  if (sheet === null) {
    ss.insertSheet(activeSprint.name);
  }

  return;
}

async function getSprintIssues() {
  const activeSprint = await getBoardActiveSprint();

  if (!activeSprint) {
    Logger.log("No active sprint found.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(activeSprint.name);

  if (!sheet) {
    Logger.log("Sheet with name '" + activeSprint.name + "' not found.");
    return;
  }

  const authHeader = PropertiesService.getScriptProperties().getProperty('JIRA_API_TOKEN');
  const url = `https://directa24.atlassian.net/rest/agile/1.0/board/${ID_BOARD}/sprint/${activeSprint.id}/issue`;
  const options = {
    method: "get",
    headers: {
      Authorization: authHeader,
    }
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() == "200") {
      const json = JSON.parse(response.getContentText());
      const issues = processIssues(json.issues);

      const dateColumns = generateDateColumns(activeSprint.startDate, activeSprint.endDate);

      sheet.clear();
      populateSheet(sheet, issues, dateColumns);
      applyFormatting(sheet, issues, dateColumns);
    }
  } catch (error) {
    Logger.log(error);
  }
}

function processIssues(issuesData) {
  // Filter issuesData by issuetype.name
  const filteredIssues = LOAD_SUBTASKS ? issuesData : issuesData.filter(issue => 
    !["[IT]Test Case Design", "[IT]Test Case Execution", "[IT] QA-Internal Testing Evidence", "[IT]Story Sub-task"].includes(issue.fields.issuetype.name)
  );

  return filteredIssues.map(issue => {
    const filteredLabels = issue.fields.labels.filter(label =>
      ['QA', 'NO_QA', 'QA-Internal'].includes(label)
    ).join(', ');

    return {
      parent: issue.fields.issuetype.name === "[IT]Test Case Design" || issue.fields.issuetype.name === "[IT]Test Case Execution" || issue.fields.issuetype.name === "[IT] QA-Internal Testing Evidence" || issue.fields.issuetype.name === "[IT]Story Sub-task"? issue.fields.parent?.key || '' : "",
      key: issue.key,
      type: issue.fields.issuetype.name || '',
      assignee: issue.fields.assignee?.displayName || '',
      summary: issue.fields.summary || '',
      status: issue.fields.status.name || '',
      priority: issue.fields.priority.name || '',
      dv_effort: issue.fields.customfield_10025 || '',
      qa_effort: issue.fields.customfield_10537 || '',
      qa_type: filteredLabels || '',
      target_start: issue.fields.customfield_10028 || '',
      target_end: issue.fields.customfield_10029 || ''
    };
  });
}

function generateDateColumns(startDate, endDate) {
  const dateColumns = [];
  const start = new Date(startDate);
  const end = new Date(endDate);

  for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
    dateColumns.push(Utilities.formatDate(new Date(d), Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  }

  // Ensure the end date is included
  if (dateColumns.length === 0 || dateColumns[dateColumns.length - 1] !== Utilities.formatDate(end, Session.getScriptTimeZone(), 'yyyy-MM-dd')) {
    dateColumns.push(Utilities.formatDate(end, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  }

  return dateColumns;
}


function populateSheet(sheet, issues, dateColumns) {
  const headers = [...Object.keys(issues[0]),...dateColumns];
  sheet.appendRow(headers);

  issues.forEach((row, rowIndex) => {
    const rowData = headers.map(header => row[header] || '');
    sheet.appendRow(rowData);

    const cell = sheet.getRange(rowIndex + 2, 2);
    const url = `https://directa24.atlassian.net/browse/${row.key}`;
    cell.setFormula(`=HYPERLINK("${url}", "${row.key}")`);
  });
}

async function applyFormatting(sheet, issues, dateColumns) {
  const activeSprint = await getBoardActiveSprint();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Apply header background and text color
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground(HEADER_BACKGROUND_COLOR);
  headerRange.setFontColor(HEADER_TEXT_COLOR);

  issues.forEach((row, rowIndex) => {
    const sheetRowIndex = rowIndex + 2;

    const rowColor = getTypeColor(row.type);
    sheet.getRange(sheetRowIndex, 1, 1, headers.length).setBackground(rowColor);

    const statusColor = getStatusColor(row.status);
    const statusColIndex = headers.indexOf('status') + 1;
    sheet.getRange(sheetRowIndex, statusColIndex).setBackground(statusColor);
  });

  await applyDateColumnColoring(sheet, issues, dateColumns);
  await applyRowGrouping(sheet, issues, headers);

  // Apply custom date format "yyyy-mm-dd" to date columns
  const startColIndex = Object.keys(issues[0]).length + 1;
  const endColIndex = startColIndex + dateColumns.length - 1;
  const dateRange = sheet.getRange(2, startColIndex, sheet.getLastRow() - 1, dateColumns.length);
  dateRange.setNumberFormat("yyyy-mm-dd");

  // Apply data validation to ensure cells contain valid dates in the format "yyyy-mm-dd"
  const dateValidationRule = SpreadsheetApp.newDataValidation()
    .requireDateBetween(new Date(activeSprint.startDate), new Date(activeSprint.endDate)) // Ensures the value is a valid date
    .setAllowInvalid(false) // Prevents entering invalid data
    .setHelpText('Please enter a valid date in the format yyyy-mm-dd') // Optional help text
    .build();

  dateRange.setDataValidation(dateValidationRule);

  USE_DEFAULT_FILTERS && sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).createFilter();
  sheet.setFrozenRows(1);

  // Determine the number of columns to freeze
  const issueColumnsCount = Object.keys(issues[0]).length;
  sheet.setFrozenColumns(issueColumnsCount);

  // Hide specified columns
  await hideColumnsByName();
}

function parseDate(dateStr) {
  const [year, month, day] = dateStr.split('-').map(Number);
  return new Date(year, month - 1, day); // Months are zero-based in JavaScript
}

async function applyDateColumnColoring(sheet, issues, dateColumns) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const today = new Date();
  today.setHours(0, 0, 0, 0); // Set time to midnight

  // Set background color for columns with dates before today (excluding header)
  headers.forEach((header, colIndex) => {
    const headerDate = new Date(header);
    headerDate.setHours(0, 0, 0, 0); // Set time to midnight
    if (headerDate < today) {
      sheet.getRange(2, colIndex + 1, sheet.getLastRow() - 1, 1).setBackground(DATES_BEFORE_TODAY_COLOR);
    }
  });

  // Apply target date color first
  issues.forEach((row, rowIndex) => {
    const sheetRowIndex = rowIndex + 2;

    dateColumns.forEach((dateColumn, colIndex) => {
      const cellDate = new Date(headers[colIndex + Object.keys(issues[0]).length]);
      const targetStart = parseDate(row.target_start);
      targetStart.setHours(0, 0, 0, 0); // Set time to midnight
      const targetEnd = parseDate(row.target_end);
      targetEnd.setHours(0, 0, 0, 0); // Set time to midnight

      if (cellDate >= targetStart && cellDate <= targetEnd) {
        sheet.getRange(sheetRowIndex, colIndex + Object.keys(issues[0]).length + 1).setBackground(TARGET_DATES_RANGE_COLOR);
      }
    });
  });

  // Apply weekend color last (excluding header)
  headers.forEach((header, colIndex) => {
    const headerDate = new Date(header);

    // Check if the date is a weekend
    const day = headerDate.getDay();
    if (day === 0 || day === 6) { // 0 is Sunday, 6 is Saturday
      sheet.getRange(2, colIndex + 1, sheet.getLastRow() - 1, 1).setBackground(WEEKEND_DATES_RANGE_COLOR);
    }
  });
}

function getTypeColor(type) {
  switch (type) {
    case "[IT]Test Case Design": return TEST_CASE_DESIGN_ROW_COLOR;
    case "[IT]Test Case Execution": return TEST_CASE_EXECUTION_ROW_COLOR;
    case "[IT] QA-Internal Testing Evidence": return QA_INTERNAL_TEST_EVIDENCE_ROW_COLOR;
    case "[IT]Story Sub-task": return STORY_SUBTASK_ROW_COLOR;
    default: return DEFAULT_COLOR;
  }
}

function getStatusColor(status) {
  switch (status) {
    case "In Analysis I Design": return IN_ANALYSIS_CELL_COLOR;
    case "Ready for Dev": return READY_FOR_DEV_CELL_COLOR;
    case "On Hold": return ON_HOLD_CELL_COLOR;
    case "In Progress": return IN_PROGRESS_CELL_COLOR;
    case "In Code Review": return IN_CODE_REVIEW_CELL_COLOR;
    case "Ready for QA": return READY_FOR_QA_CELL_COLOR;
    case "In QA": return IN_QA_CELL_COLOR;
    case "Resolved": return RESOLVED_CELL_COLOR;
    case "TO DEPLOY": return TO_DEPLOY_CELL_COLOR;
    case "Done": return DONE_CELL_COLOR;
    default: return DEFAULT_COLOR;
  }
}

async function hideColumnsByName() {
  const activeSprint = await getBoardActiveSprint();

  if (!activeSprint) {
    Logger.log("No active sprint found.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(activeSprint.name);

  if (!sheet) {
    Logger.log("Sheet with name '" + activeSprint.name + "' not found.");
    return;
  }

  const columnsToHide = ["parent", "dv_effort", "qa_effort"];
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  columnsToHide.forEach(columnName => {
    const colIndex = headers.indexOf(columnName);
    if (colIndex !== -1) {
      sheet.hideColumns(colIndex + 1);
    }
  });
}

async function applyRowGrouping(sheet, issues, headers) {
  const groupedRows = {};

  issues.forEach((row, rowIndex) => {
    const sheetRowIndex = rowIndex + 2;
    if (row.type === "[IT]Test Case Design" || row.type === "[IT]Test Case Execution" || row.type === "[IT] QA-Internal Testing Evidence" || row.type === "[IT]Story Sub-task") {
      if (!groupedRows[row.parent]) {
        groupedRows[row.parent] = [];
      }
      groupedRows[row.parent].push(sheetRowIndex);
    }
  });

  for (const parent in groupedRows) {
    const rows = groupedRows[parent];
    if (rows.length > 0) {
      rows.forEach(row => {
        sheet.getRange(row, 1, 1, headers.length).shiftRowGroupDepth(1);
      });
    }
  }
}

async function removeAllGroupsFromSheet() {
  const activeSprint = await getBoardActiveSprint();

  if (!activeSprint) {
    Logger.log("No active sprint found.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(activeSprint.name);

  if (!sheet) {
    Logger.log("Sheet with name '" + activeSprint.name + "' not found.");
    return;
  }

  const lastRow = sheet.getDataRange().getLastRow();

  for (let row = 1; row <= lastRow; row++) {
    while (sheet.getRowGroupDepth(row) > 0) {
      sheet.getRowGroup(row, sheet.getRowGroupDepth(row)).remove();
    }
  }
}

async function removeAllComments() {
  const activeSprint = await getBoardActiveSprint();

  if (!activeSprint) {
    Logger.log("No active sprint found.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(activeSprint.name);

  if (!sheet) {
    Logger.log("Sheet with name '" + activeSprint.name + "' not found.");
    return;
  }

  const range = sheet.getDataRange();
  const comments = range.getComments();
  
  for (let i = 0; i < comments.length; i++) {
    for (let j = 0; j < comments[i].length; j++) {
      if (comments[i][j]) {
        sheet.getRange(i + 1, j + 1).setComment('');
      }
    }
  }
}

async function removeAllFilters() {
  const activeSprint = await getBoardActiveSprint();

  if (!activeSprint) {
    Logger.log("No active sprint found.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(activeSprint.name);

  if (!sheet) {
    Logger.log("Sheet with name '" + activeSprint.name + "' not found.");
    return;
  }

  const filter = sheet.getFilter();

  if (filter) {
    filter.remove();
    return;
  } else {
    Logger.log("No filters found on sheet '" + activeSprint.name + "'.");
    return;
  }
}

async function getResources() {
  const url = `https://rough-sun-7350.tines.com/api/v1/global_resources/182785`;
  const options = {
    method: "get",
    headers: {
      Authorization: PropertiesService.getScriptProperties().getProperty('TINES_API_TOKEN'),
    }
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() == "200") {
      const json = JSON.parse(response.getContentText());
      const jsonData = json.value;

      return jsonData;
    }
  } catch (error) {
    Logger.log(error);
  }
}

async function getDetails() {
    const activeSprint = await getBoardActiveSprint();

    if (!activeSprint) {
      Logger.log("No active sprint found.");
      return;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(activeSprint.name);

    if (!sheet) {
      Logger.log("Sheet with name '" + activeSprint.name + "' not found.");
      return;
    }

    const resources = await getResources();
    const jsonData = JSON.parse(resources);

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const formattedHeaders = headers.map(function(header) {
      const date = new Date(header);
      const year = date.getFullYear();
      const month = ('0' + (date.getMonth() + 1)).slice(-2);
      const day = ('0' + date.getDate()).slice(-2);
      return year + '-' + month + '-' + day;
    });

    const issues = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues().flat();

    jsonData.forEach(function(entry) {
      const issue = entry.issue;
      const date = entry.date;
      const detail = entry.detail;
      const status = entry.status;

      const rowIndex = issues.indexOf(issue) + 2;
      if (rowIndex < 2) return;

      const columnIndex = formattedHeaders.indexOf(date) + 1;
      if (columnIndex < 1) return;

      sheet.getRange(rowIndex, columnIndex).setComment(`[${status}] ${detail}`);
    });

  return;
}

async function onTargetDateEdition(e) {
  const sheet = e.source.getActiveSheet();
  const range = e.range;

  const row = range.getRow();
  const column = range.getColumn();
  let value = range.getValue();

  // Check if the value is a Date object or a date string
  if (Object.prototype.toString.call(value) === '[object Date]' || !isNaN(Date.parse(value))) {
    const date = new Date(value);
    value = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd'); // Format the date directly
  }

  // Retrieve the headers (assume headers are in the first row)
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  // Retrieve the header value of the edited column
  const headerValue = headers[column - 1]; // Subtract 1 to convert from 1-based to 0-based index

  // Map header values to field names
  const fieldMapping = {
    'target_start': 'target_start',
    'target_end': 'target_end'
  };

  // Determine the field to update based on header value
  const field = fieldMapping[headerValue];

  if (field) {
    // Change the background color of the edited cell if it matches target_start or target_end
    range.setBackground(EDITED_CELL_COLOR);

    // Find the index of the "key" column
    const keyColIndex = headers.indexOf('key') + 1; // Add 1 to convert from 0-based to 1-based index

    // Retrieve the row key value using the key column index
    const rowKeyValue = sheet.getRange(row, keyColIndex).getValue();

    try {
      await uploadTargets(rowKeyValue, field, value);
    } catch (error) {
      Logger.log('Error updating issue: ' + error);
    }
  } else {
    Logger.log('No matching field for header: ' + headerValue);
  }
}

async function uploadTargets(issueKey, field, value) {
           
  const fieldMappings = {
    "target_start": "customfield_10028",
    "target_end": "customfield_10029"
  };

  const customFieldId = fieldMappings[field];
  
  if (!customFieldId) {
    throw new Error('Invalid field provided');
  }

  const url = `https://directa24.atlassian.net/rest/api/3/issue/${issueKey}?returnIssue=true`;

  const payload = JSON.stringify({
    "fields": {
      [customFieldId]: value
    }
  });

  const options = {
    method: "PUT",
    headers: {
      "Content-Type": "application/json",
      Authorization: PropertiesService.getScriptProperties().getProperty('JIRA_API_TOKEN')
    },
    payload: payload
  };

  try {
    const response = UrlFetchApp.fetch(url, options);

    if (await response.getResponseCode() == 200) {
      Logger.log('Issue updated successfully');
    } else {
      Logger.log('Failed to update issue: ' + response.getContentText());
    }
  } catch (error) {
    Logger.log('Error: ' + error);
  }
}

async function downloadActiveSprintIssues(){
  await removeAllFilters();
  await removeAllGroupsFromSheet();
  await removeAllComments();
  await getSprintSheet();
  await getSprintIssues();
  USE_DAILY_TASK_STATUS_CHECK && await  getDetails();
  return;
}
