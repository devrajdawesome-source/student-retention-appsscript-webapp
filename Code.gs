/**
 * ============================================================
 * CT DROPOUT MANAGEMENT WEB APP
 * ============================================================
 *
 * Source sheet:
 *   Working Data - CT
 *
 * New sheets:
 *   CT_WebApp_Cases
 *   CT_Interaction_Log
 *   CT_WebApp_Config
 *
 * The source sheet is READ ONLY for this script.
 * No values are written back to Working Data - CT.
 */

const CT_APP = Object.freeze({
  SOURCE_SHEET: 'Working Data - CT',
  CASES_SHEET: 'CT_WebApp_Cases',
  LOG_SHEET: 'CT_Interaction_Log',
  CONFIG_SHEET: 'CT_WebApp_Config',

  TIMEZONE: 'Asia/Kolkata',
  MAX_CASES_RETURNED: 500,

  APP_HEADERS: [
    'WebApp Case Key',
    'WebApp Source Row',
    'WebApp Assigned POC',
    'WebApp Case Status',
    'WebApp Manual Reasons Timeline',
    'WebApp Latest Manual Reason',
    'WebApp Latest Interaction Date',
    'WebApp Updated By',
    'WebApp Updated At',
    'WebApp Created At'
  ],

  LOG_HEADERS: [
    'Interaction ID',
    'Case Key',
    'Source Row',
    'Admission No',
    'Student Name',
    'Campus',
    'Assigned POC',
    'Interaction Date',
    'Calling Status',
    'Call Status',
    'Call Frequency',
    'Dropout Bucket',
    'Case Status',
    'Next Follow-up Date',
    'Detailed Manual Reason',
    'Timeline Entry',
    'Entered By',
    'Created At'
  ]
});


/**
 * Adds a custom menu to the spreadsheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CT Web App')
    .addItem('1. Initial Setup', 'setupApp')
    .addItem('2. Sync Cases Now', 'syncCases')
    .addItem('3. Create 15-Minute Sync Trigger', 'createSyncTrigger')
    .addSeparator()
    .addItem('Open Configuration Sheet', 'openConfigSheet')
    .addItem('Open Cases Sheet', 'openCasesSheet')
    .addItem('Open Interaction Log', 'openLogSheet')
    .addToUi();
}


/**
 * Loads the web application.
 */
function doGet() {
  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Student Retention & Dropout Management')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


/**
 * First-time setup.
 *
 * Run this manually from Apps Script while the live spreadsheet is open.
 */
function setupApp() {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (!activeSpreadsheet) {
    throw new Error(
      'Open the live Google Spreadsheet and run setupApp from its bound Apps Script project.'
    );
  }

  PropertiesService.getScriptProperties()
    .setProperty('SPREADSHEET_ID', activeSpreadsheet.getId());

  const ownerEmail =
    Session.getEffectiveUser().getEmail() ||
    Session.getActiveUser().getEmail() ||
    '';

  PropertiesService.getScriptProperties()
    .setProperty('OWNER_EMAIL', ownerEmail);

  const sourceSheet = activeSpreadsheet.getSheetByName(CT_APP.SOURCE_SHEET);

  if (!sourceSheet) {
    throw new Error(
      'Source sheet "' + CT_APP.SOURCE_SHEET + '" was not found. ' +
      'Check the tab name and update CT_APP.SOURCE_SHEET if required.'
    );
  }

  ensureLogSheet_();
  ensureConfigSheet_();
  syncCases();
  formatAllAppSheets_();

  SpreadsheetApp.getUi().alert(
    'Setup complete',
    'The following tabs are ready:\n\n' +
    '• ' + CT_APP.CASES_SHEET + '\n' +
    '• ' + CT_APP.LOG_SHEET + '\n' +
    '• ' + CT_APP.CONFIG_SHEET + '\n\n' +
    'Your original Working Data - CT tab was not modified.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return {
    success: true,
    message: 'Setup completed successfully.'
  };
}


/**
 * Gets the spreadsheet from the ID stored during setup.
 */
function getSpreadsheet_() {
  const properties = PropertiesService.getScriptProperties();
  let spreadsheetId = properties.getProperty('SPREADSHEET_ID');

  if (!spreadsheetId) {
    const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    if (!activeSpreadsheet) {
      throw new Error(
        'Spreadsheet ID is not configured. Run setupApp first.'
      );
    }

    spreadsheetId = activeSpreadsheet.getId();
    properties.setProperty('SPREADSHEET_ID', spreadsheetId);
  }

  return SpreadsheetApp.openById(spreadsheetId);
}


/**
 * Creates the permanent interaction log.
 */
function ensureLogSheet_() {
  const spreadsheet = getSpreadsheet_();
  let sheet = spreadsheet.getSheetByName(CT_APP.LOG_SHEET);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(CT_APP.LOG_SHEET);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CT_APP.LOG_HEADERS.length)
      .setValues([CT_APP.LOG_HEADERS]);
  }

  sheet.setFrozenRows(1);

  const admissionColumn =
    CT_APP.LOG_HEADERS.indexOf('Admission No') + 1;

  if (admissionColumn > 0) {
    sheet.getRange(2, admissionColumn, Math.max(sheet.getMaxRows() - 1, 1), 1)
      .setNumberFormat('@');
  }

  formatHeader_(sheet, CT_APP.LOG_HEADERS.length);
}


/**
 * Creates configuration options and the initial administrator.
 */
function ensureConfigSheet_() {
  const spreadsheet = getSpreadsheet_();
  let sheet = spreadsheet.getSheetByName(CT_APP.CONFIG_SHEET);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(CT_APP.CONFIG_SHEET);
  }

  const headers = [
    'Type',
    'Value',
    'Email',
    'POC',
    'Role',
    'Active'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    const ownerEmail =
      PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL') || '';

    const rows = [
      ['USER', '', ownerEmail, '', 'Admin', true],

      ['CALL_STATUS', 'Connected', '', '', '', true],
      ['CALL_STATUS', 'Not Reachable', '', '', '', true],
      ['CALL_STATUS', 'Switched Off', '', '', '', true],
      ['CALL_STATUS', 'Call Back Requested', '', '', '', true],
      ['CALL_STATUS', 'Call Not Needed', '', '', '', true],
      ['CALL_STATUS', 'Pending', '', '', '', true],
      ['CALL_STATUS', 'Wrong Number', '', '', '', true],
      ['CALL_STATUS', 'Disconnected', '', '', '', true],

      ['CALL_FREQUENCY', '1', '', '', '', true],
      ['CALL_FREQUENCY', '2', '', '', '', true],
      ['CALL_FREQUENCY', '3', '', '', '', true],
      ['CALL_FREQUENCY', '4+', '', '', '', true],
      ['CALL_FREQUENCY', 'NA', '', '', '', true],

      ['CASE_STATUS', 'Open', '', '', '', true],
      ['CASE_STATUS', 'Follow Up', '', '', '', true],
      ['CASE_STATUS', 'Revived', '', '', '', true],
      ['CASE_STATUS', 'Dropout Marked', '', '', '', true],
      ['CASE_STATUS', 'No Follow Up', '', '', '', true],
      ['CASE_STATUS', 'Closed', '', '', '', true],

      ['BUCKET', 'Financial- Affordability', '', '', '', true],
      ['BUCKET', 'Financial- Loan Dependency', '', '', '', true],
      ['BUCKET', 'Better Opportunity', '', '', '', true],
      ['BUCKET', 'Personal Issues', '', '', '', true],
      ['BUCKET', 'Compliance', '', '', '', true],
      ['BUCKET', 'Batch Push/Cancel', '', '', '', true],
      ['BUCKET', 'Expectations Mismatch during counselling', '', '', '', true],
      ['BUCKET', "Didn't liked/understood the course", '', '', '', true],
      ['BUCKET', 'Not Captured', '', '', '', true],
      ['BUCKET', 'Others', '', '', '', true],
      ['BUCKET', 'NA', '', '', '', true]
    ];

    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }

  addMissingPOCsToConfig_(sheet);

  sheet.setFrozenRows(1);
  formatHeader_(sheet, headers.length);

  sheet.autoResizeColumns(1, headers.length);
  sheet.setColumnWidth(3, 240);
  sheet.setColumnWidth(4, 140);
}


/**
 * Reads POCs from Working Data - CT and adds missing POCs to Config.
 */
function addMissingPOCsToConfig_(configSheet) {
  const spreadsheet = getSpreadsheet_();
  const sourceSheet = spreadsheet.getSheetByName(CT_APP.SOURCE_SHEET);

  if (!sourceSheet || sourceSheet.getLastRow() < 2) {
    return;
  }

  const data = sourceSheet.getDataRange().getDisplayValues();
  const headers = data[0];
  const normalizedHeaders = headers.map(normalizeHeader_);

  const pocIndex = findColumnIndex_(
    normalizedHeaders,
    ['poc'],
    false
  );

  if (pocIndex === -1) {
    return;
  }

  const sourcePOCs = [...new Set(
    data.slice(1)
      .map(row => String(row[pocIndex] || '').trim())
      .filter(Boolean)
  )].sort();

  const configData = configSheet.getDataRange().getDisplayValues();

  const existingPOCs = new Set(
    configData.slice(1)
      .filter(row =>
        String(row[0] || '').trim().toUpperCase() === 'POC' &&
        isActiveValue_(row[5])
      )
      .map(row => String(row[1] || '').trim().toLowerCase())
  );

  const missingRows = sourcePOCs
    .filter(poc => !existingPOCs.has(poc.toLowerCase()))
    .map(poc => ['POC', poc, '', '', '', true]);

  if (missingRows.length > 0) {
    configSheet
      .getRange(
        configSheet.getLastRow() + 1,
        1,
        missingRows.length,
        6
      )
      .setValues(missingRows);
  }
}


/**
 * Synchronises Working Data - CT into CT_WebApp_Cases.
 *
 * Existing web-app timeline and web-app fields are preserved.
 * The source Working Data - CT tab is not edited.
 */
function syncCases() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const spreadsheet = getSpreadsheet_();
    const sourceSheet = spreadsheet.getSheetByName(CT_APP.SOURCE_SHEET);

    if (!sourceSheet) {
      throw new Error(
        'Source sheet "' + CT_APP.SOURCE_SHEET + '" was not found.'
      );
    }

    if (sourceSheet.getLastRow() < 2) {
      throw new Error('The source sheet does not contain case data.');
    }

    const sourceData = sourceSheet.getDataRange().getDisplayValues();
    const sourceHeaders = sourceData[0];
    const normalizedHeaders = sourceHeaders.map(normalizeHeader_);

    const admissionIndex = findColumnIndex_(
      normalizedHeaders,
      ['admission no', 'admission number', 'admission no'],
      false
    );

    const studentIdIndex = findColumnIndex_(
      normalizedHeaders,
      ['student id'],
      false
    );

    const batchIdIndex = findColumnIndex_(
      normalizedHeaders,
      ['batch id'],
      false
    );

    const dropoutInitiateDateIndex = findColumnIndex_(
      normalizedHeaders,
      ['dropout initiate date'],
      false
    );

    const sourcePOCIndex = findColumnIndex_(
      normalizedHeaders,
      ['poc'],
      false
    );

    const detailedReasonIndex = findColumnIndex_(
      normalizedHeaders,
      ['detailed reasons poc', 'detailed reasons'],
      false
    );

    const lastUpdatedIndex = findColumnIndex_(
      normalizedHeaders,
      ['last updated'],
      true
    );

    const dropoutMarkedIndex = findColumnIndex_(
      normalizedHeaders,
      [
        'dropout marked yes no poc',
        'dropout marked yes no'
      ],
      false
    );

    if (admissionIndex === -1) {
      throw new Error(
        'Admission No column was not found in Working Data - CT.'
      );
    }

    let casesSheet = spreadsheet.getSheetByName(CT_APP.CASES_SHEET);

    if (!casesSheet) {
      casesSheet = spreadsheet.insertSheet(CT_APP.CASES_SHEET);
    }

    const existingAppData = getExistingAppData_(casesSheet);
    const outputHeaders = sourceHeaders.concat(CT_APP.APP_HEADERS);

    const createdAtNow = formatDateTime_(new Date());
    const outputRows = [];

    sourceData.slice(1).forEach((sourceRow, arrayIndex) => {
      const admissionNo =
        cleanText_(sourceRow[admissionIndex]) ||
        cleanText_(sourceRow[studentIdIndex]);

      if (!admissionNo) {
        return;
      }

      const batchId =
        batchIdIndex >= 0
          ? cleanText_(sourceRow[batchIdIndex])
          : '';

      const dropoutInitiateDate =
        dropoutInitiateDateIndex >= 0
          ? cleanText_(sourceRow[dropoutInitiateDateIndex])
          : '';

      const caseKey = createCaseKey_(
        admissionNo,
        batchId,
        dropoutInitiateDate
      );

      const existing = existingAppData[caseKey] || {};

      const sourcePOC =
        sourcePOCIndex >= 0
          ? cleanText_(sourceRow[sourcePOCIndex])
          : '';

      const detailedReason =
        detailedReasonIndex >= 0
          ? cleanText_(sourceRow[detailedReasonIndex])
          : '';

      const legacyDate =
        lastUpdatedIndex >= 0
          ? cleanText_(sourceRow[lastUpdatedIndex])
          : '';

      let timeline =
        existing['WebApp Manual Reasons Timeline'] || '';

      /*
       * Import the existing detailed reason only when the case is first
       * copied into the app. This avoids duplicating it on every sync.
       */
      if (!timeline && detailedReason) {
        timeline =
          (legacyDate || 'Legacy import') +
          ' - ' +
          detailedReason;
      }

      let caseStatus =
        existing['WebApp Case Status'] || '';

      if (!caseStatus) {
        const markedValue =
          dropoutMarkedIndex >= 0
            ? cleanText_(sourceRow[dropoutMarkedIndex])
            : '';

        caseStatus = inferCaseStatus_(markedValue);
      }

      const appValues = [
        caseKey,
        arrayIndex + 2,
        existing['WebApp Assigned POC'] || sourcePOC,
        caseStatus,
        timeline,
        existing['WebApp Latest Manual Reason'] || '',
        existing['WebApp Latest Interaction Date'] || '',
        existing['WebApp Updated By'] || '',
        existing['WebApp Updated At'] || '',
        existing['WebApp Created At'] || createdAtNow
      ];

      outputRows.push(sourceRow.concat(appValues));
    });

    casesSheet.clearContents();

    casesSheet
      .getRange(1, 1, 1, outputHeaders.length)
      .setValues([outputHeaders]);

    if (outputRows.length > 0) {
      casesSheet
        .getRange(2, 1, outputRows.length, outputHeaders.length)
        .setValues(outputRows);
    }

    casesSheet.setFrozenRows(1);
    formatHeader_(casesSheet, outputHeaders.length);
    formatCasesSheet_(casesSheet, outputHeaders);

    ensureLogSheet_();
    ensureConfigSheet_();

    return {
      success: true,
      rowsSynced: outputRows.length,
      message:
        outputRows.length +
        ' cases synced without modifying Working Data - CT.'
    };
  } finally {
    lock.releaseLock();
  }
}


/**
 * Saves previous WebApp columns before source data is refreshed.
 */
function getExistingAppData_(casesSheet) {
  if (casesSheet.getLastRow() < 2) {
    return {};
  }

  const data = casesSheet.getDataRange().getDisplayValues();
  const headers = data[0];

  const keyIndex = headers.indexOf('WebApp Case Key');

  if (keyIndex === -1) {
    return {};
  }

  const result = {};

  data.slice(1).forEach(row => {
    const caseKey = cleanText_(row[keyIndex]);

    if (!caseKey) {
      return;
    }

    result[caseKey] = {};

    CT_APP.APP_HEADERS.forEach(header => {
      const columnIndex = headers.indexOf(header);

      if (columnIndex >= 0) {
        result[caseKey][header] = row[columnIndex] || '';
      }
    });
  });

  return result;
}


/**
 * Returns app configuration and current-user information.
 */
function getAppBootstrap() {
  const config = getConfigData_();
  const user = resolveCurrentUser_(config);

  return {
    user: user,
    accessAllowed: user.allowed,
    accessMessage: user.message,

    pocs: config.pocs,
    callStatuses: config.callStatuses,
    callFrequencies: config.callFrequencies,
    caseStatuses: config.caseStatuses,
    buckets: config.buckets,

    today: Utilities.formatDate(
      new Date(),
      CT_APP.TIMEZONE,
      'yyyy-MM-dd'
    )
  };
}


/**
 * Returns filtered cases to the web app.
 */
function getCases(filters) {
  filters = filters || {};

  const config = getConfigData_();
  const user = resolveCurrentUser_(config);

  assertAccess_(user);

  const spreadsheet = getSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(CT_APP.CASES_SHEET);

  if (!sheet || sheet.getLastRow() < 2) {
    return {
      items: [],
      total: 0
    };
  }

  const data = sheet.getDataRange().getDisplayValues();
  const headers = data[0];
  const normalizedHeaders = headers.map(normalizeHeader_);

  const searchText =
    cleanText_(filters.search).toLowerCase();

  const requestedPOC =
    cleanText_(filters.poc);

  const requestedStatus =
    cleanText_(filters.status);

  const effectivePOC =
    isPOCRole_(user.role)
      ? user.poc
      : requestedPOC;

  let cases = data.slice(1).map(row =>
    mapCaseRow_(row, headers, normalizedHeaders)
  );

  cases = cases.filter(caseRecord => {
    if (
      effectivePOC &&
      caseRecord.assignedPoc.toLowerCase() !==
        effectivePOC.toLowerCase()
    ) {
      return false;
    }

    if (
      requestedStatus &&
      caseRecord.caseStatus.toLowerCase() !==
        requestedStatus.toLowerCase()
    ) {
      return false;
    }

    if (searchText) {
      const searchable = [
        caseRecord.admissionNo,
        caseRecord.studentName,
        caseRecord.contactNumber,
        caseRecord.campus,
        caseRecord.batch,
        caseRecord.program,
        caseRecord.assignedPoc
      ].join(' ').toLowerCase();

      if (!searchable.includes(searchText)) {
        return false;
      }
    }

    return true;
  });

  const total = cases.length;

  return {
    items: cases.slice(0, CT_APP.MAX_CASES_RETURNED),
    total: total
  };
}


/**
 * Saves a new manual reason and appends it to the same timeline cell.
 */
function saveInteraction(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    payload = payload || {};

    const config = getConfigData_();
    const user = resolveCurrentUser_(config);

    assertAccess_(user);

    const caseKey = cleanText_(payload.caseKey);
    const reason = cleanText_(payload.reason);

    if (!caseKey) {
      throw new Error('Case key is missing.');
    }

    if (!reason) {
      throw new Error('Detailed manual reason is required.');
    }

    const spreadsheet = getSpreadsheet_();
    const casesSheet = spreadsheet.getSheetByName(CT_APP.CASES_SHEET);

    if (!casesSheet || casesSheet.getLastRow() < 2) {
      throw new Error('Web app cases sheet is empty.');
    }

    const range = casesSheet.getDataRange();
    const data = range.getDisplayValues();
    const headers = data[0];
    const normalizedHeaders = headers.map(normalizeHeader_);

    const caseKeyIndex = headers.indexOf('WebApp Case Key');

    if (caseKeyIndex === -1) {
      throw new Error(
        'WebApp Case Key column was not found. Run setupApp again.'
      );
    }

    let matchedArrayIndex = -1;

    for (let i = 1; i < data.length; i++) {
      if (cleanText_(data[i][caseKeyIndex]) === caseKey) {
        matchedArrayIndex = i;
        break;
      }
    }

    if (matchedArrayIndex === -1) {
      throw new Error(
        'Case was not found. Sync the cases and try again.'
      );
    }

    const row = data[matchedArrayIndex];
    const sheetRowNumber = matchedArrayIndex + 1;

    const assignedPOCIndex =
      headers.indexOf('WebApp Assigned POC');

    const caseStatusIndex =
      headers.indexOf('WebApp Case Status');

    const timelineIndex =
      headers.indexOf('WebApp Manual Reasons Timeline');

    const latestReasonIndex =
      headers.indexOf('WebApp Latest Manual Reason');

    const latestInteractionIndex =
      headers.indexOf('WebApp Latest Interaction Date');

    const updatedByIndex =
      headers.indexOf('WebApp Updated By');

    const updatedAtIndex =
      headers.indexOf('WebApp Updated At');

    const sourceRowIndex =
      headers.indexOf('WebApp Source Row');

    const existingAssignedPOC =
      assignedPOCIndex >= 0
        ? cleanText_(row[assignedPOCIndex])
        : '';

    if (
      isPOCRole_(user.role) &&
      user.poc &&
      existingAssignedPOC.toLowerCase() !==
        user.poc.toLowerCase()
    ) {
      throw new Error(
        'You are not authorised to update this case.'
      );
    }

    const interactionDate = parseClientDate_(
      payload.interactionDate
    );

    const formattedInteractionDate =
      Utilities.formatDate(
        interactionDate,
        CT_APP.TIMEZONE,
        'dd-MMM-yyyy'
      );

    const timelineEntry =
      formattedInteractionDate + ' - ' + reason;

    const existingTimeline =
      timelineIndex >= 0
        ? cleanText_(row[timelineIndex])
        : '';

    const updatedTimeline =
      existingTimeline
        ? existingTimeline + '\n\n' + timelineEntry
        : timelineEntry;

    let assignedPOC = existingAssignedPOC;

    if (
      isAdminOrLead_(user.role) &&
      cleanText_(payload.assignedPoc)
    ) {
      assignedPOC = cleanText_(payload.assignedPoc);
    }

    let newCaseStatus =
      cleanText_(payload.caseStatus) ||
      cleanText_(row[caseStatusIndex]) ||
      'Open';

    const updatedAt = formatDateTime_(new Date());

    if (assignedPOCIndex >= 0) {
      row[assignedPOCIndex] = assignedPOC;
    }

    if (caseStatusIndex >= 0) {
      row[caseStatusIndex] = newCaseStatus;
    }

    if (timelineIndex >= 0) {
      row[timelineIndex] = updatedTimeline;
    }

    if (latestReasonIndex >= 0) {
      row[latestReasonIndex] = reason;
    }

    if (latestInteractionIndex >= 0) {
      row[latestInteractionIndex] =
        formattedInteractionDate;
    }

    if (updatedByIndex >= 0) {
      row[updatedByIndex] = user.email;
    }

    if (updatedAtIndex >= 0) {
      row[updatedAtIndex] = updatedAt;
    }

    casesSheet
      .getRange(sheetRowNumber, 1, 1, headers.length)
      .setValues([row]);

    const updatedCase = mapCaseRow_(
      row,
      headers,
      normalizedHeaders
    );

    const logSheet = spreadsheet.getSheetByName(
      CT_APP.LOG_SHEET
    );

    const sourceRow =
      sourceRowIndex >= 0
        ? cleanText_(row[sourceRowIndex])
        : '';

    const logRow = [
      Utilities.getUuid(),
      caseKey,
      sourceRow,
      updatedCase.admissionNo,
      updatedCase.studentName,
      updatedCase.campus,
      assignedPOC,
      formattedInteractionDate,
      cleanText_(payload.callingStatus),
      cleanText_(payload.callStatus),
      cleanText_(payload.callFrequency),
      cleanText_(payload.bucket),
      newCaseStatus,
      formatOptionalClientDate_(payload.nextFollowUpDate),
      reason,
      timelineEntry,
      user.email,
      updatedAt
    ];

    logSheet.appendRow(logRow);

    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Interaction saved successfully.',
      caseRecord: updatedCase
    };
  } finally {
    lock.releaseLock();
  }
}


/**
 * Allows only an Admin or Lead to run sync through the web app.
 */
function runSyncFromWeb() {
  const config = getConfigData_();
  const user = resolveCurrentUser_(config);

  assertAccess_(user);

  if (!isAdminOrLead_(user.role)) {
    throw new Error(
      'Only an Admin or Lead can run a manual sync.'
    );
  }

  return syncCases();
}


/**
 * Creates an automatic 15-minute sync trigger.
 */
function createSyncTrigger() {
  const existingTriggers =
    ScriptApp.getProjectTriggers();

  existingTriggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'syncCases') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('syncCases')
    .timeBased()
    .everyMinutes(15)
    .create();

  SpreadsheetApp.getUi().alert(
    'Automatic sync created',
    'Working Data - CT will be copied into ' +
    CT_APP.CASES_SHEET +
    ' approximately every 15 minutes.\n\n' +
    'Existing WebApp timelines and logs will be preserved.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );

  return {
    success: true,
    message: '15-minute sync trigger created.'
  };
}


/**
 * Reads all active configuration values.
 */
function getConfigData_() {
  ensureConfigSheet_();

  const spreadsheet = getSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(
    CT_APP.CONFIG_SHEET
  );

  const data = sheet.getDataRange().getDisplayValues();

  const result = {
    pocs: [],
    callStatuses: [],
    callFrequencies: [],
    caseStatuses: [],
    buckets: [],
    users: []
  };

  data.slice(1).forEach(row => {
    const type = cleanText_(row[0]).toUpperCase();
    const value = cleanText_(row[1]);
    const email = cleanText_(row[2]).toLowerCase();
    const poc = cleanText_(row[3]);
    const role = cleanText_(row[4]);
    const active = isActiveValue_(row[5]);

    if (!active) {
      return;
    }

    switch (type) {
      case 'POC':
        if (value) {
          result.pocs.push(value);
        }
        break;

      case 'CALL_STATUS':
        if (value) {
          result.callStatuses.push(value);
        }
        break;

      case 'CALL_FREQUENCY':
        if (value) {
          result.callFrequencies.push(value);
        }
        break;

      case 'CASE_STATUS':
        if (value) {
          result.caseStatuses.push(value);
        }
        break;

      case 'BUCKET':
        if (value) {
          result.buckets.push(value);
        }
        break;

      case 'USER':
        if (email) {
          result.users.push({
            email: email,
            poc: poc,
            role: role || 'POC'
          });
        }
        break;
    }
  });

  result.pocs = uniqueSorted_(result.pocs);
  result.callStatuses = uniqueSorted_(result.callStatuses);
  result.callFrequencies = uniqueSorted_(result.callFrequencies);
  result.caseStatuses = uniqueSorted_(result.caseStatuses);
  result.buckets = uniqueSorted_(result.buckets);

  return result;
}


/**
 * Determines the current user's permission.
 */
function resolveCurrentUser_(config) {
  const email =
    cleanText_(
      Session.getActiveUser().getEmail()
    ).toLowerCase() || 'guest@example.com';

  // Check if configured in CT_WebApp_Config
  const user = config.users.find(
    configuredUser =>
      configuredUser.email.toLowerCase() === email
  );

  // IF FOUND: return configured privileges
  if (user) {
    return {
      email: email,
      poc: user.poc || '',
      role: user.role || 'Admin',
      allowed: true,
      message: ''
    };
  }

  // IF NOT FOUND: Fallback to allow public/guest access as Admin
  return {
    email: email,
    poc: '',           // Unrestricted view (sees all POC cases)
    role: 'Admin',     // Gives full permissions in Web App
    allowed: true,
    message: ''
  };
}


/**
 * Converts a cases-sheet row into a web-app object.
 */
function mapCaseRow_(row, headers, normalizedHeaders) {
  const appAssignedPOC =
    getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp assigned poc'],
      false
    );

  const sourcePOC =
    getValueByAliases_(
      row,
      normalizedHeaders,
      ['poc'],
      false
    );

  return {
    caseKey: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp case key'],
      false
    ),

    sourceRow: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp source row'],
      false
    ),

    studentId: getValueByAliases_(
      row,
      normalizedHeaders,
      ['student id'],
      false
    ),

    admissionNo: getValueByAliases_(
      row,
      normalizedHeaders,
      ['admission no', 'admission number'],
      false
    ),

    studentName: getValueByAliases_(
      row,
      normalizedHeaders,
      ['student name'],
      false
    ),

    campus: getValueByAliases_(
      row,
      normalizedHeaders,
      ['campus'],
      true
    ),

    currentStatus: getValueByAliases_(
      row,
      normalizedHeaders,
      ['current status'],
      false
    ),

    liveStatus: getValueByAliases_(
      row,
      normalizedHeaders,
      ['live status'],
      false
    ),

    batch: getValueByAliases_(
      row,
      normalizedHeaders,
      ['batch'],
      true
    ),

    batchId: getValueByAliases_(
      row,
      normalizedHeaders,
      ['batch id'],
      false
    ),

    program: getValueByAliases_(
      row,
      normalizedHeaders,
      ['program name', 'program'],
      false
    ),

    planType: getValueByAliases_(
      row,
      normalizedHeaders,
      ['plan type'],
      false
    ),

    dropoutInitiateDate: getValueByAliases_(
      row,
      normalizedHeaders,
      ['dropout initiate date'],
      false
    ),

    overdueAmount: getValueByAliases_(
      row,
      normalizedHeaders,
      ['overdue amount'],
      false
    ),

    outstandingDays: getValueByAliases_(
      row,
      normalizedHeaders,
      ['outstanding days'],
      false
    ),

    contactNumber: getValueByAliases_(
      row,
      normalizedHeaders,
      ['contact number'],
      false
    ),

    assignedPoc: appAssignedPOC || sourcePOC,

    sourceCallingStatus: getValueByAliases_(
      row,
      normalizedHeaders,
      ['calling status poc', 'calling status'],
      false
    ),

    sourceCallStatus: getValueByAliases_(
      row,
      normalizedHeaders,
      ['call status poc', 'call status'],
      false
    ),

    sourceCallFrequency: getValueByAliases_(
      row,
      normalizedHeaders,
      ['call frequency poc', 'call frequency'],
      false
    ),

    sourceDetailedReason: getValueByAliases_(
      row,
      normalizedHeaders,
      ['detailed reasons poc', 'detailed reasons'],
      false
    ),

    dropoutMarked: getValueByAliases_(
      row,
      normalizedHeaders,
      [
        'dropout marked yes no poc',
        'dropout marked yes no'
      ],
      false
    ),

    dropoutDate: getValueByAliases_(
      row,
      normalizedHeaders,
      ['dropout date'],
      true
    ),

    dropoutMonth: getValueByAliases_(
      row,
      normalizedHeaders,
      ['dropout month'],
      true
    ),

    dropoutBucket: getValueByAliases_(
      row,
      normalizedHeaders,
      ['dropout bucketing poc', 'dropout bucketing'],
      false
    ),

    category: getValueByAliases_(
      row,
      normalizedHeaders,
      ['category'],
      true
    ),

    totalNotices: getValueByAliases_(
      row,
      normalizedHeaders,
      ['total notices sent'],
      true
    ),

    notice1: getValueByAliases_(
      row,
      normalizedHeaders,
      ['n1'],
      true
    ),

    notice2: getValueByAliases_(
      row,
      normalizedHeaders,
      ['n2'],
      true
    ),

    notice3: getValueByAliases_(
      row,
      normalizedHeaders,
      ['n3'],
      true
    ),

    notice4: getValueByAliases_(
      row,
      normalizedHeaders,
      ['n4'],
      true
    ),

    caseStatus: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp case status'],
      false
    ),

    timeline: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp manual reasons timeline'],
      false
    ),

    latestReason: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp latest manual reason'],
      false
    ),

    latestInteractionDate: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp latest interaction date'],
      false
    ),

    updatedBy: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp updated by'],
      false
    ),

    updatedAt: getValueByAliases_(
      row,
      normalizedHeaders,
      ['webapp updated at'],
      false
    )
  };
}


/**
 * Formats the app sheets.
 */
function formatAllAppSheets_() {
  const spreadsheet = getSpreadsheet_();

  const casesSheet =
    spreadsheet.getSheetByName(CT_APP.CASES_SHEET);

  const logSheet =
    spreadsheet.getSheetByName(CT_APP.LOG_SHEET);

  const configSheet =
    spreadsheet.getSheetByName(CT_APP.CONFIG_SHEET);

  if (casesSheet && casesSheet.getLastColumn() > 0) {
    const headers =
      casesSheet
        .getRange(1, 1, 1, casesSheet.getLastColumn())
        .getDisplayValues()[0];

    formatCasesSheet_(casesSheet, headers);
  }

  if (logSheet && logSheet.getLastColumn() > 0) {
    formatHeader_(logSheet, logSheet.getLastColumn());
  }

  if (configSheet && configSheet.getLastColumn() > 0) {
    formatHeader_(configSheet, configSheet.getLastColumn());
  }
}


function formatCasesSheet_(sheet, headers) {
  sheet.setFrozenRows(1);

  const timelineIndex =
    headers.indexOf('WebApp Manual Reasons Timeline') + 1;

  const admissionIndex = headers.findIndex(
    header =>
      normalizeHeader_(header) === 'admission no'
  ) + 1;

  const contactIndex = headers.findIndex(
    header =>
      normalizeHeader_(header) === 'contact number'
  ) + 1;

  if (timelineIndex > 0) {
    sheet.setColumnWidth(timelineIndex, 520);

    if (sheet.getMaxRows() > 1) {
      sheet
        .getRange(
          2,
          timelineIndex,
          sheet.getMaxRows() - 1,
          1
        )
        .setWrap(true)
        .setVerticalAlignment('top');
    }
  }

  if (admissionIndex > 0 && sheet.getMaxRows() > 1) {
    sheet
      .getRange(
        2,
        admissionIndex,
        sheet.getMaxRows() - 1,
        1
      )
      .setNumberFormat('@');
  }

  if (contactIndex > 0 && sheet.getMaxRows() > 1) {
    sheet
      .getRange(
        2,
        contactIndex,
        sheet.getMaxRows() - 1,
        1
      )
      .setNumberFormat('@');
  }

  formatHeader_(sheet, headers.length);
}


function formatHeader_(sheet, numberOfColumns) {
  if (numberOfColumns < 1) {
    return;
  }

  sheet
    .getRange(1, 1, 1, numberOfColumns)
    .setBackground('#123B5D')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setWrap(true)
    .setVerticalAlignment('middle');
}


/**
 * Opens app sheets from the custom menu.
 */
function openConfigSheet() {
  activateSheet_(CT_APP.CONFIG_SHEET);
}


function openCasesSheet() {
  activateSheet_(CT_APP.CASES_SHEET);
}


function openLogSheet() {
  activateSheet_(CT_APP.LOG_SHEET);
}


function activateSheet_(sheetName) {
  const spreadsheet = getSpreadsheet_();
  const sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    throw new Error(
      sheetName + ' does not exist. Run setupApp first.'
    );
  }

  spreadsheet.setActiveSheet(sheet);
}


/**
 * Helper functions.
 */
function normalizeHeader_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[\r\n_]+/g, ' ')
    .replace(/[()]/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}


function findColumnIndex_(
  normalizedHeaders,
  aliases,
  preferLast
) {
  const normalizedAliases =
    aliases.map(normalizeHeader_);

  if (preferLast) {
    for (
      let i = normalizedHeaders.length - 1;
      i >= 0;
      i--
    ) {
      if (
        normalizedAliases.includes(
          normalizedHeaders[i]
        )
      ) {
        return i;
      }
    }

    return -1;
  }

  for (let i = 0; i < normalizedHeaders.length; i++) {
    if (
      normalizedAliases.includes(
        normalizedHeaders[i]
      )
    ) {
      return i;
    }
  }

  return -1;
}


function getValueByAliases_(
  row,
  normalizedHeaders,
  aliases,
  preferLast
) {
  const index = findColumnIndex_(
    normalizedHeaders,
    aliases,
    preferLast
  );

  if (index === -1) {
    return '';
  }

  return cleanText_(row[index]);
}


function cleanText_(value) {
  if (value === null || value === undefined) {
    return '';
  }

  return String(value).trim();
}


function createCaseKey_(
  admissionNo,
  batchId,
  dropoutInitiateDate
) {
  return [
    cleanText_(admissionNo),
    cleanText_(batchId) || 'NO-BATCH',
    cleanText_(dropoutInitiateDate) || 'NO-DATE'
  ].join('|');
}


function inferCaseStatus_(dropoutMarkedValue) {
  const value =
    cleanText_(dropoutMarkedValue).toLowerCase();

  if (value.includes('revived')) {
    return 'Revived';
  }

  if (value.includes('no- follow up')) {
    return 'Follow Up';
  }

  if (value.includes('no follow up')) {
    return 'Follow Up';
  }

  if (value === 'yes') {
    return 'Dropout Marked';
  }

  return 'Open';
}


function parseClientDate_(dateString) {
  const value = cleanText_(dateString);

  if (!value) {
    return new Date();
  }

  const parts = value.split('-');

  if (parts.length !== 3) {
    throw new Error('Interaction date is invalid.');
  }

  const year = Number(parts[0]);
  const month = Number(parts[1]);
  const day = Number(parts[2]);

  if (!year || !month || !day) {
    throw new Error('Interaction date is invalid.');
  }

  return new Date(year, month - 1, day, 12, 0, 0);
}


function formatOptionalClientDate_(dateString) {
  const value = cleanText_(dateString);

  if (!value) {
    return '';
  }

  return Utilities.formatDate(
    parseClientDate_(value),
    CT_APP.TIMEZONE,
    'dd-MMM-yyyy'
  );
}


function formatDateTime_(date) {
  return Utilities.formatDate(
    date,
    CT_APP.TIMEZONE,
    'dd-MMM-yyyy HH:mm:ss'
  );
}


function uniqueSorted_(values) {
  return [...new Set(
    values
      .map(cleanText_)
      .filter(Boolean)
  )].sort((a, b) => a.localeCompare(b));
}


function isActiveValue_(value) {
  const normalized =
    cleanText_(value).toLowerCase();

  return (
    normalized === 'true' ||
    normalized === 'yes' ||
    normalized === '1' ||
    normalized === 'active'
  );
}


function assertAccess_(user) {
  if (!user || !user.allowed) {
    throw new Error(
      user && user.message
        ? user.message
        : 'You are not authorised to access this application.'
    );
  }
}


function isAdminOrLead_(role) {
  const normalized =
    cleanText_(role).toLowerCase();

  return (
    normalized === 'admin' ||
    normalized === 'lead' ||
    normalized === 'team lead'
  );
}


function isPOCRole_(role) {
  return cleanText_(role).toLowerCase() === 'poc';
}
