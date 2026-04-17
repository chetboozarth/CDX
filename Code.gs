const CLEANUP_EXPORT = {
  sheetName: 'Gmail Cleanup Export',
  query: 'in:anywhere -in:spam -in:trash',
  maxResultsPerPage: 100,
  maxMessagesPerRun: 1000,
  maxRuntimeMs: 5 * 60 * 1000,
  stateKey: 'gmailCleanupExportState',
  actions: [
    '',
    'keep',
    'delete',
    'delete_candidate',
    'unsubscribe',
    'archive_candidate',
  ],
  actionLabels: {
    keep: 'Cleanup/Keep',
    delete: 'Cleanup/Delete Candidate',
    delete_candidate: 'Cleanup/Delete Candidate',
    unsubscribe: 'Cleanup/Unsubscribe',
    archive_candidate: 'Cleanup/Archive Candidate',
  },
  columns: [
    'messageId',
    'threadId',
    'senderName',
    'senderEmail',
    'subject',
    'date',
    'internalDate',
    'sizeEstimate',
    'currentLabels',
    'hasAttachments',
    'snippet',
    'isUnread',
    'isStarred',
    'isImportant',
    'action',
    'notes',
  ],
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gmail Cleanup')
    .addItem('Start new export', 'startGmailCleanupExport')
    .addItem('Continue export', 'continueGmailCleanupExport')
    .addItem('Show export status', 'showGmailCleanupExportStatus')
    .addSeparator()
    .addItem('Apply cleanup labels from sheet', 'applyCleanupLabelsFromSheet')
    .addSeparator()
    .addItem('Reset export state only', 'resetGmailCleanupExportState')
    .addToUi();
}

function startGmailCleanupExport() {
  const sheet = getOrCreateExportSheet_();
  sheet.clear();
  sheet.getRange(1, 1, 1, CLEANUP_EXPORT.columns.length).setValues([CLEANUP_EXPORT.columns]);
  sheet.setFrozenRows(1);
  sheet.getRange('A1:P1').setFontWeight('bold');
  sheet.autoResizeColumns(1, CLEANUP_EXPORT.columns.length);
  applyActionValidation_(sheet);

  const state = {
    pageToken: '',
    exportedCount: 0,
    query: CLEANUP_EXPORT.query,
    startedAt: new Date().toISOString(),
    finishedAt: '',
  };
  saveExportState_(state);

  continueGmailCleanupExport();
}

function continueGmailCleanupExport() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    SpreadsheetApp.getUi().alert('Another Gmail cleanup export appears to be running. Try again in a minute.');
    return;
  }

  try {
    let state = getExportState_();
    if (!state) {
      state = {
        pageToken: '',
        exportedCount: 0,
        query: CLEANUP_EXPORT.query,
        startedAt: new Date().toISOString(),
        finishedAt: '',
      };
      saveExportState_(state);
    }

    if (state.finishedAt) {
      SpreadsheetApp.getUi().alert(`Export is already complete. Exported ${state.exportedCount} messages.`);
      return;
    }

    const sheet = getOrCreateExportSheet_();
    ensureHeader_(sheet);

    const started = Date.now();
    let runCount = 0;
    let pageToken = state.pageToken || undefined;

    while (Date.now() - started < CLEANUP_EXPORT.maxRuntimeMs && runCount < CLEANUP_EXPORT.maxMessagesPerRun) {
      const page = Gmail.Users.Messages.list('me', {
        q: state.query,
        maxResults: Math.min(CLEANUP_EXPORT.maxResultsPerPage, CLEANUP_EXPORT.maxMessagesPerRun - runCount),
        pageToken,
      });

      const messages = page.messages || [];
      if (messages.length === 0) {
        state.finishedAt = new Date().toISOString();
        saveExportState_(state);
        SpreadsheetApp.getUi().alert(`Export complete. Exported ${state.exportedCount} messages.`);
        return;
      }

      const rows = messages.map((messageRef) => buildExportRow_(messageRef.id));
      appendRows_(sheet, rows);

      runCount += rows.length;
      state.exportedCount += rows.length;
      pageToken = page.nextPageToken;
      state.pageToken = pageToken || '';
      saveExportState_(state);

      if (!pageToken) {
        state.finishedAt = new Date().toISOString();
        saveExportState_(state);
        SpreadsheetApp.getUi().alert(`Export complete. Exported ${state.exportedCount} messages.`);
        return;
      }
    }

    SpreadsheetApp.getUi().alert(
      `Export paused after ${runCount} messages this run and ${state.exportedCount} total. Use Gmail Cleanup > Continue export to keep going.`
    );
  } finally {
    lock.releaseLock();
  }
}

function showGmailCleanupExportStatus() {
  const state = getExportState_();
  if (!state) {
    SpreadsheetApp.getUi().alert('No export has been started yet.');
    return;
  }

  const status = state.finishedAt ? `Finished at: ${state.finishedAt}` : 'Status: paused or in progress';
  SpreadsheetApp.getUi().alert(
    [
      status,
      `Messages exported: ${state.exportedCount}`,
      `Query: ${state.query}`,
      `Started at: ${state.startedAt}`,
    ].join('\n')
  );
}

function resetGmailCleanupExportState() {
  PropertiesService.getScriptProperties().deleteProperty(CLEANUP_EXPORT.stateKey);
  SpreadsheetApp.getUi().alert('Export state reset. Existing sheet rows were not changed.');
}

function applyCleanupLabelsFromSheet() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Apply cleanup labels?',
    'This will add Cleanup labels to messages with a valid action. It will not delete, archive, or remove labels from any email.',
    ui.ButtonSet.OK_CANCEL
  );

  if (response !== ui.Button.OK) {
    ui.alert('Import canceled. No Gmail messages were changed.');
    return;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    ui.alert('Another Gmail cleanup action appears to be running. Try again in a minute.');
    return;
  }

  try {
    const sheet = getOrCreateExportSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      ui.alert('No message rows found to import.');
      return;
    }

    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const messageIdColumn = header.indexOf('messageId') + 1;
    const actionColumn = header.indexOf('action') + 1;

    if (!messageIdColumn || !actionColumn) {
      ui.alert('Import requires messageId and action columns.');
      return;
    }

    const rowCount = lastRow - 1;
    const values = sheet
      .getRange(2, 1, rowCount, sheet.getLastColumn())
      .getValues();
    const groupedMessageIds = {};
    let blankActionCount = 0;
    let invalidActionCount = 0;
    let missingMessageIdCount = 0;

    values.forEach((row) => {
      const messageId = String(row[messageIdColumn - 1] || '').trim();
      const action = normalizeAction_(row[actionColumn - 1]);

      if (!messageId) {
        missingMessageIdCount += 1;
        return;
      }

      if (!action) {
        blankActionCount += 1;
        return;
      }

      const labelName = CLEANUP_EXPORT.actionLabels[action];
      if (!labelName) {
        invalidActionCount += 1;
        return;
      }

      if (!groupedMessageIds[labelName]) {
        groupedMessageIds[labelName] = [];
      }
      groupedMessageIds[labelName].push(messageId);
    });

    const labelNamesToApply = Object.keys(groupedMessageIds);
    const labelIdsByName = getOrCreateCleanupLabels_(labelNamesToApply);
    const results = labelNamesToApply.map((labelName) => {
      const messageIds = unique_(groupedMessageIds[labelName]);
      batchAddLabel_(messageIds, labelIdsByName[labelName]);
      return `${labelName}: ${messageIds.length}`;
    });

    ui.alert(
      [
        'Import complete. Labels were added only; no messages were deleted or archived.',
        results.length ? results.join('\n') : 'No labels were applied.',
        `Skipped blank actions: ${blankActionCount}`,
        `Skipped invalid actions: ${invalidActionCount}`,
        `Skipped missing message IDs: ${missingMessageIdCount}`,
      ].join('\n')
    );
  } finally {
    lock.releaseLock();
  }
}

function buildExportRow_(messageId) {
  const message = Gmail.Users.Messages.get('me', messageId, {
    format: 'metadata',
    metadataHeaders: ['From', 'Subject', 'Date'],
  });

  const headers = headersByName_(message.payload && message.payload.headers ? message.payload.headers : []);
  const from = parseFromHeader_(headers.from || '');
  const labelIds = message.labelIds || [];
  const internalDate = message.internalDate ? new Date(Number(message.internalDate)) : '';

  return [
    message.id || '',
    message.threadId || '',
    from.name,
    from.email,
    headers.subject || '',
    headers.date || '',
    internalDate,
    message.sizeEstimate || '',
    labelIds.join(', '),
    hasAttachments_(message.payload),
    message.snippet || '',
    labelIds.indexOf('UNREAD') !== -1,
    labelIds.indexOf('STARRED') !== -1,
    labelIds.indexOf('IMPORTANT') !== -1,
    '',
    '',
  ];
}

function headersByName_(headers) {
  return headers.reduce((result, header) => {
    result[String(header.name || '').toLowerCase()] = header.value || '';
    return result;
  }, {});
}

function parseFromHeader_(fromHeader) {
  const fallback = { name: '', email: fromHeader };
  if (!fromHeader) {
    return { name: '', email: '' };
  }

  const match = fromHeader.match(/^(?:"?([^"]*)"?\s)?<([^>]+)>$/);
  if (!match) {
    return fallback;
  }

  return {
    name: decodeMimeWords_(String(match[1] || '').trim()),
    email: String(match[2] || '').trim(),
  };
}

function decodeMimeWords_(value) {
  if (!value || value.indexOf('=?') === -1) {
    return value;
  }

  return value.replace(/=\?UTF-8\?([QB])\?([^?]+)\?=/gi, (_, encoding, encoded) => {
    if (encoding.toUpperCase() === 'B') {
      return Utilities.newBlob(Utilities.base64Decode(encoded)).getDataAsString('UTF-8');
    }

    try {
      return decodeURIComponent(encoded.replace(/_/g, ' ').replace(/=([0-9A-F]{2})/gi, '%$1'));
    } catch (error) {
      return encoded;
    }
  });
}

function hasAttachments_(part) {
  if (!part) {
    return false;
  }

  const filename = part.filename || '';
  if (filename) {
    return true;
  }

  const parts = part.parts || [];
  return parts.some((child) => hasAttachments_(child));
}

function getOrCreateExportSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  return spreadsheet.getSheetByName(CLEANUP_EXPORT.sheetName) || spreadsheet.insertSheet(CLEANUP_EXPORT.sheetName);
}

function ensureHeader_(sheet) {
  const firstRow = sheet.getRange(1, 1, 1, CLEANUP_EXPORT.columns.length).getValues()[0];
  const hasHeader = firstRow.join('') !== '';
  if (!hasHeader) {
    sheet.getRange(1, 1, 1, CLEANUP_EXPORT.columns.length).setValues([CLEANUP_EXPORT.columns]);
    sheet.setFrozenRows(1);
    sheet.getRange('A1:P1').setFontWeight('bold');
    applyActionValidation_(sheet);
  }
}

function appendRows_(sheet, rows) {
  if (rows.length === 0) {
    return;
  }

  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, CLEANUP_EXPORT.columns.length).setValues(rows);
}

function applyActionValidation_(sheet) {
  const actionColumn = CLEANUP_EXPORT.columns.indexOf('action') + 1;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CLEANUP_EXPORT.actions, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, actionColumn, sheet.getMaxRows() - 1, 1).setDataValidation(rule);
}

function normalizeAction_(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, '_')
    .replace(/-/g, '_');
}

function getOrCreateCleanupLabels_(wantedLabelNames) {
  const uniqueLabelNames = unique_(wantedLabelNames);
  const existingLabels = Gmail.Users.Labels.list('me').labels || [];
  const labelsByName = existingLabels.reduce((result, label) => {
    result[label.name] = label.id;
    return result;
  }, {});

  uniqueLabelNames.forEach((labelName) => {
    if (!labelsByName[labelName]) {
      const created = Gmail.Users.Labels.create(
        {
          name: labelName,
          labelListVisibility: 'labelShow',
          messageListVisibility: 'show',
        },
        'me'
      );
      labelsByName[labelName] = created.id;
    }
  });

  return labelsByName;
}

function batchAddLabel_(messageIds, labelId) {
  const batchSize = 1000;
  for (let start = 0; start < messageIds.length; start += batchSize) {
    Gmail.Users.Messages.batchModify(
      {
        ids: messageIds.slice(start, start + batchSize),
        addLabelIds: [labelId],
        removeLabelIds: [],
      },
      'me'
    );
  }
}

function unique_(values) {
  return Array.from(new Set(values));
}

function getExportState_() {
  const raw = PropertiesService.getScriptProperties().getProperty(CLEANUP_EXPORT.stateKey);
  return raw ? JSON.parse(raw) : null;
}

function saveExportState_(state) {
  PropertiesService.getScriptProperties().setProperty(CLEANUP_EXPORT.stateKey, JSON.stringify(state));
}
