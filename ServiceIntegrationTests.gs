/**
 * ServiceIntegrationTests.gs
 * Live integration checks for Drive, Gmail, attachment saving, and Sheets writes.
 *
 * Set the test inputs below before running runServiceIntegrationReport().
 */

const SERVICE_TEST_CONFIG = {
  projectCode: 'PRJ-001',
  projectName: 'Test Project',
  watchFolderId: 'https://drive.google.com/drive/folders/1RbzddmME5bDoLyMSAgLHeWCZxixPXZ_0',
  attachFolderId: 'https://drive.google.com/drive/folders/1pd1qNgRwdyrPENVYjSwKqa2eXFttFsCO',
  emailLookbackDays: 30,
};

function runServiceIntegrationReport() {
  const config = getServiceTestConfig();
  const results = [];

  results.push(runNamedTest_('AI normalization', () => testAiNormalization_()));
  results.push(runNamedTest_('Email thread overwrite', () => testEmailThreadOverwriteAndPrompt_()));
  results.push(runNamedTest_('AI providers', () => testAiProvidersLive_()));
  results.push(runNamedTest_('Email search', () => testEmailSearchLive_(config)));
  results.push(runNamedTest_('Folder scan', () => testFolderWatcherScanLive_(config)));
  results.push(runNamedTest_('Monitor routing', () => testMonitorRoutingLive_()));
  results.push(runNamedTest_('Attachment save', () => testSaveAttachmentsLive_(config)));
  results.push(runNamedTest_('Sheet write', () => testSheetLoggingLive_()));

  const passed = results.filter(r => r.status === 'PASS').length;
  const failed = results.filter(r => r.status === 'FAIL').length;
  const report = {
    ranAt: new Date().toISOString(),
    summary: {
      total: results.length,
      passed: passed,
      failed: failed,
    },
    results: results,
  };

  Logger.log('[TEST] ' + JSON.stringify(report, null, 2));
  return report;
}

function runAiProviderSmokeTest() {
  const prompt = '{"summary":"smoke test","decisions":[],"actions":[],"participants":""}';
  const results = [];

  results.push(runNamedTest_('Gemini', () => testGeminiProviderLive_(prompt)));
  results.push(runNamedTest_('Groq', () => testGroqProviderLive_(prompt)));

  const report = {
    ranAt: new Date().toISOString(),
    results: results,
  };

  Logger.log('[TEST] ' + JSON.stringify(report, null, 2));
  return report;
}

function testGeminiProviderLive_(prompt) {
  const apiKey = getAiProviderApiKey_('Gemini');
  if (!apiKey) {
    throw new Error('Gemini API key not configured');
  }

  const resp = UrlFetchApp.fetch(SETTINGS.GEMINI_API_BASE_URL + '/models/' + SETTINGS.GEMINI_MODEL + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        temperature: 0.2,
        responseMimeType: 'application/json',
      },
    }),
    muteHttpExceptions: true,
  });

  const code = resp.getResponseCode();
  if (code !== 200) {
    throw new Error('Gemini HTTP ' + code + ': ' + resp.getContentText().substring(0, 200));
  }

  return JSON.parse(resp.getContentText());
}

function testGroqProviderLive_(prompt) {
  const apiKey = getAiProviderApiKey_('Groq');
  if (!apiKey) {
    throw new Error('Groq API key not configured');
  }

  const resp = UrlFetchApp.fetch(SETTINGS.GROQ_API_BASE_URL + '/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify({
      model: SETTINGS.GROQ_MODEL,
      messages: [
        { role: 'system', content: 'Return only valid JSON.' },
        { role: 'user', content: prompt },
      ],
      temperature: 0.2,
    }),
    muteHttpExceptions: true,
  });

  const code = resp.getResponseCode();
  if (code !== 200) {
    throw new Error('Groq HTTP ' + code + ': ' + resp.getContentText().substring(0, 200));
  }

  return JSON.parse(resp.getContentText());
}

function getServiceTestConfig() {
  const projectCode = String(SERVICE_TEST_CONFIG.projectCode || '').trim();
  const watchFolderId = String(SERVICE_TEST_CONFIG.watchFolderId || '').trim();
  const attachFolderId = String(SERVICE_TEST_CONFIG.attachFolderId || '').trim();
  const emailLookbackDays = Number(SERVICE_TEST_CONFIG.emailLookbackDays || 30);

  if (!projectCode) {
    throw new Error('Missing test config value: SERVICE_TEST_CONFIG.projectCode');
  }
  if (!watchFolderId) {
    throw new Error('Missing test config value: SERVICE_TEST_CONFIG.watchFolderId');
  }

  return {
    projectCode: projectCode,
    watchFolderId: watchFolderId,
    attachFolderId: attachFolderId || null,
    emailLookbackDays: isNaN(emailLookbackDays) || emailLookbackDays <= 0 ? 30 : emailLookbackDays,
  };
}

function runNamedTest_(name, fn) {
  const started = Date.now();
  try {
    const detail = fn() || {};
    return {
      name: name,
      status: 'PASS',
      durationMs: Date.now() - started,
      detail: detail,
    };
  } catch (e) {
    return {
      name: name,
      status: 'FAIL',
      durationMs: Date.now() - started,
      error: e.message,
    };
  }
}

function testEmailSearchLive_(config) {
  const sinceDate = new Date(Date.now() - config.emailLookbackDays * 24 * 60 * 60 * 1000);
  const projectLabelName = GmailLabelManager.buildProjectLabelName({
    code: config.projectCode,
    name: config.projectName,
  });
  const subjectResult = EmailWatcher.searchProjectSubjectThreads({
    projectCode: config.projectCode,
    sinceDate: sinceDate,
  });
  const labelResult = EmailWatcher.searchProjectLabelThreads({
    projectLabelName: projectLabelName,
  });

  assertTrue_(typeof subjectResult.query === 'string' && subjectResult.query.length > 0, 'Expected a Gmail subject query string.');
  assertTrue_(subjectResult.query.indexOf('subject:"' + config.projectCode + '"') !== -1, 'Expected subject matching in Gmail query.');
  assertTrue_(typeof labelResult.query === 'string' && labelResult.query.length > 0, 'Expected a Gmail label query string.');
  assertTrue_(labelResult.query.indexOf('label:"' + projectLabelName + '"') !== -1, 'Expected project label matching in Gmail query.');
  assertTrue_(Array.isArray(subjectResult.threads), 'Expected GmailApp.search to return an array.');
  assertTrue_(Array.isArray(labelResult.threads), 'Expected GmailApp.search to return an array.');

  return {
    subjectQuery: subjectResult.query,
    labelQuery: labelResult.query,
    subjectThreadCount: subjectResult.threads.length,
    labelThreadCount: labelResult.threads.length,
    sinceDate: sinceDate.toISOString(),
  };
}

function testFolderWatcherScanLive_(config) {
  const folder = DriveApp.getFolderById(config.watchFolderId);
  const fileName = 'pi-test-scan-' + Date.now() + '.txt';
  const startedAt = new Date(Date.now() - 2000);
  const file = folder.createFile(fileName, 'folder watcher integration test');

  try {
    Utilities.sleep(1200);
    const result = FolderWatcher.check({
      folderId: config.watchFolderId,
      recurse: true,
      sinceDate: startedAt,
    });

    const matches = result.created.concat(result.updated).filter(r => r.id === file.getId());
    assertTrue_(matches.length === 1, 'Expected the new file to be detected by FolderWatcher.check().');

    return {
      fileId: file.getId(),
      fileName: fileName,
      detectedAs: matches[0].createdAt === matches[0].updatedAt ? 'created' : 'created_or_updated',
      checkedAt: result.checkedAt,
    };
  } finally {
    file.setTrashed(true);
  }
}

function testSaveAttachmentsLive_(config) {
  const attachFolder = config.attachFolderId
    ? DriveApp.getFolderById(config.attachFolderId)
    : DriveApp.createFolder('pi-test-attachments-' + Date.now());

  const attachmentName = 'pi-test-attachment-' + Date.now() + '.txt';
  const blob = Utilities.newBlob('attachment integration test', 'text/plain', attachmentName);
  const message = {
    getId: function () { return 'pi-test-message'; },
    getAttachments: function () { return [blob]; },
  };
  const project = {
    attachFolderUrl: 'https://drive.google.com/drive/folders/' + attachFolder.getId(),
  };

  const before = listFileNamesInFolder_(attachFolder);
  const savedLinks = saveAttachments(message, project);
  const after = listFileNamesInFolder_(attachFolder);
  const createdName = after.filter(name => before.indexOf(name) === -1)[0];
  const createdFile = createdName ? findFileByName_(attachFolder, createdName) : null;

  try {
    assertTrue_(savedLinks.indexOf('https://drive.google.com/') !== -1, 'Expected saveAttachments() to report Drive links.');
    assertTrue_(createdFile && savedLinks.indexOf(createdFile.getUrl()) !== -1, 'Expected saveAttachments() to report the created file URL.');
    assertEquals_(attachmentName, createdName, 'Expected saveAttachments() to create a file in Drive.');

    return {
      folderId: attachFolder.getId(),
      savedLinks: savedLinks,
    };
  } finally {
    trashFilesByName_(attachFolder, [attachmentName]);
    if (!config.attachFolderId) {
      DriveApp.getFolderById(attachFolder.getId()).setTrashed(true);
    }
  }
}

function testMonitorRoutingLive_() {
  const rootFolder = DriveApp.createFolder('pi-test-monitor-root-' + Date.now());
  const monitorFolder = rootFolder.createFolder('monitor');
  const meetingFolder = rootFolder.createFolder('meeting');
  const fileName = 'pi-test-monitor-file-' + Date.now() + '.txt';
  const file = monitorFolder.createFile(fileName, 'PRJ-999\nMeeting notes header\nBody content');
  const projectLookup = buildProjectLookup([{
    code: 'PRJ-999',
    name: 'Test Project',
    description: '',
    rootFolderUrl: '',
    attachFolderUrl: '',
    meetingFolderUrl: 'https://drive.google.com/drive/folders/' + meetingFolder.getId(),
  }]);

  try {
    moveMonitoredFileToProjectMeetingFolder({
      id: file.getId(),
      name: file.getName(),
      mimeType: file.getMimeType(),
      createdAt: file.getDateCreated().toISOString(),
      updatedAt: file.getLastUpdated().toISOString(),
      url: file.getUrl(),
      parentId: monitorFolder.getId(),
      isFolder: false,
    }, projectLookup);

    const parentIds = [];
    const parents = DriveApp.getFileById(file.getId()).getParents();
    while (parents.hasNext()) {
      parentIds.push(parents.next().getId());
    }

    assertTrue_(parentIds.indexOf(meetingFolder.getId()) !== -1, 'Expected monitored file to be moved into the meeting folder.');

    return {
      fileId: file.getId(),
      fromFolderId: monitorFolder.getId(),
      toFolderId: meetingFolder.getId(),
    };
  } finally {
    DriveApp.getFileById(file.getId()).setTrashed(true);
    meetingFolder.setTrashed(true);
    monitorFolder.setTrashed(true);
    rootFolder.setTrashed(true);
  }
}

function testSheetLoggingLive_() {
  const spreadsheet = SpreadsheetApp.create('PI Test Logs ' + Date.now());
  const sheet = spreadsheet.getSheets()[0];
  sheet.setName(SETTINGS.LOGS_TAB_NAME);

  const originalGetSheet = getSheet;
  try {
    getSheet = function (tabName) {
      if (tabName !== SETTINGS.LOGS_TAB_NAME) {
        throw new Error('Unexpected tab request during sheet test: ' + tabName);
      }
      return sheet;
    };

    const row = buildLogRow({
      projectCode: 'PRJ-999',
      sourceType: 'Email',
      itemId: 'item-1',
      threadId: 'thread-1',
      title: 'Integration Test Row',
      date: new Date().toISOString(),
      participants: 'Tester',
      from: 'from@example.com',
      to: 'to@example.com',
      summary: 'summary',
      decisions: 'decision',
      actions: 'action\nowner\ndue',
      attachments: 'file.txt',
      link: 'https://example.com',
    });

    appendLogRow(row);
    assertEquals_(1, sheet.getLastRow(), 'Expected appendLogRow() to add one row.');

    const updated = row.slice();
    updated[LOG_COLS.TITLE] = 'Updated Title';
    overwriteLogRow(1, updated);

    const values = sheet.getRange(1, 1, 1, LOG_COL_COUNT).getValues()[0];
    assertEquals_('Updated Title', values[LOG_COLS.TITLE], 'Expected overwriteLogRow() to update the row.');

    return {
      spreadsheetId: spreadsheet.getId(),
      rowCount: sheet.getLastRow(),
      updatedTitle: values[LOG_COLS.TITLE],
    };
  } finally {
    getSheet = originalGetSheet;
    DriveApp.getFileById(spreadsheet.getId()).setTrashed(true);
  }
}

function testAiNormalization_() {
  const normalized = normalizeAiResult_({
    summary: ['First point', 'Second point'],
    decisions: ['Approve scope'],
    actions: [
      { action: 'Send proposal', owner: 'Liam', due_date: '2026-03-26' },
      { action: '', owner: '', due_date: '' },
    ],
    participants: ['Alex', 'Sam'],
  }, '{}');

  assertEquals_('First point\nSecond point', normalized.summary, 'Expected summary arrays to be flattened to newline-delimited text.');
  assertEquals_(1, normalized.actions.length, 'Expected blank actions to be removed.');
  assertEquals_('Alex\nSam', normalized.participants, 'Expected participants arrays to be flattened to newline-delimited text.');

  const row = buildLogRow({
    projectCode: 'PRJ-999',
    sourceType: 'Meeting',
    itemId: 'item-1',
    threadId: '',
    title: 'Structured Summary',
    date: new Date().toISOString(),
    participants: normalized.participants,
    from: '',
    to: '',
    summary: ['Unexpected', 'Array'],
    decisions: normalized.decisions,
    actions: normalized.actions,
    attachments: '',
    link: 'https://example.com',
  });

  assertEquals_('Unexpected\nArray', row[LOG_COLS.SUMMARY], 'Expected buildLogRow() to coerce array summaries to plain text.');
  assertTrue_(row[LOG_COLS.ACTIONS].indexOf('Send proposal') !== -1, 'Expected buildLogRow() to stringify structured action objects.');

  return {
    summary: normalized.summary,
    actionCount: normalized.actions.length,
    rowSummary: row[LOG_COLS.SUMMARY],
  };
}

function testEmailThreadOverwriteAndPrompt_() {
  const prompt = buildEmailPrompt(
    'Thread subject',
    'owner@example.com',
    'client@example.com',
    '',
    new Date('2026-03-31T10:00:00Z').toISOString(),
    'Latest message body',
    'Message 1\nBody 1\n\n---\n\nMessage 2 [LATEST]\nBody 2'
  );

  assertTrue_(prompt.indexOf('full email thread') !== -1, 'Expected the prompt to request analysis of the full thread.');
  assertTrue_(prompt.indexOf('explicitly stated') !== -1, 'Expected the prompt to forbid inference.');
  assertTrue_(prompt.indexOf('unresolved actions explicitly mentioned') !== -1, 'Expected the prompt to focus actions on explicit unresolved items.');

  const originalCallAi = callAi;
  const originalAppendLogRow = appendLogRow;
  const originalOverwriteLogRow = overwriteLogRow;
  const originalEnsureLabel = GmailLabelManager.ensureThreadHasProjectLabel;
  const originalLogFlow = logFlow;

  let appendCalls = 0;
  let overwriteCalls = 0;
  let capturedRow = null;

  try {
    callAi = function () {
      return {
        summary: 'Thread summary',
        decisions: ['Decision made'],
        actions: [{ action: 'Send follow-up', owner: 'Owner', due_date: '' }],
        participants: '',
      };
    };
    appendLogRow = function (rowData) {
      appendCalls++;
      capturedRow = rowData;
      return 12;
    };
    overwriteLogRow = function (rowNumber, rowData) {
      overwriteCalls++;
      capturedRow = rowData;
      assertEquals_(7, rowNumber, 'Expected the previous thread row to be overwritten in place.');
    };
    GmailLabelManager.ensureThreadHasProjectLabel = function () {};
    logFlow = function () {};

    const ownerEmail = 'owner@example.com';
    const thread = {
      getId: function () { return 'thread-123'; },
      getMessages: function () {
        return [
          {
            getId: function () { return 'message-old'; },
            getFrom: function () { return 'client@example.com'; },
            getTo: function () { return ownerEmail; },
            getCc: function () { return ''; },
            getSubject: function () { return 'Thread subject'; },
            getPlainBody: function () { return 'Earlier context'; },
            getDate: function () { return new Date('2026-03-30T10:00:00Z'); },
          },
          {
            getId: function () { return 'message-new'; },
            getFrom: function () { return 'client@example.com'; },
            getTo: function () { return ownerEmail; },
            getCc: function () { return ''; },
            getSubject: function () { return 'Thread subject'; },
            getPlainBody: function () { return 'Latest body'; },
            getDate: function () { return new Date('2026-03-31T10:00:00Z'); },
          },
        ];
      },
    };

    const loggedEmailThreads = {
      'thread-123': { rowNumber: 7, itemId: 'message-old' },
    };

    const processedCount = processThreadEmails(thread, { code: 'PRJ-001' }, loggedEmailThreads, ownerEmail);

    assertEquals_(1, processedCount, 'Expected a changed thread to be processed once.');
    assertEquals_(0, appendCalls, 'Expected an existing thread row to be updated instead of appended.');
    assertEquals_(1, overwriteCalls, 'Expected the existing thread row to be overwritten.');
    assertEquals_('message-new', loggedEmailThreads['thread-123'].itemId, 'Expected the latest message id to be stored for the thread.');
    assertEquals_('message-new', capturedRow[LOG_COLS.ITEM_ID], 'Expected the log row to store the latest message id.');
    assertEquals_('thread-123', capturedRow[LOG_COLS.THREAD_ID], 'Expected the log row to stay keyed by thread id.');

    return {
      promptValidated: true,
      overwritten: overwriteCalls,
      latestMessageId: loggedEmailThreads['thread-123'].itemId,
    };
  } finally {
    callAi = originalCallAi;
    appendLogRow = originalAppendLogRow;
    overwriteLogRow = originalOverwriteLogRow;
    GmailLabelManager.ensureThreadHasProjectLabel = originalEnsureLabel;
    logFlow = originalLogFlow;
  }
}

function testAiProvidersLive_() {
  const prompt = '{"summary":"ok","decisions":[],"actions":[],"participants":""}';
  const providers = ['Gemini', 'Groq'];
  const results = [];

  providers.forEach(providerName => {
    const hasKey = !!getAiProviderApiKey_(providerName);

    if (!hasKey) {
      results.push({ provider: providerName, status: 'SKIPPED', reason: 'API key not configured' });
      return;
    }

    const response = callAiProviderByName(providerName, prompt, { indent: 0 });
    assertTrue_(response && typeof response.summary === 'string', 'Expected ' + providerName + ' to return a parsed AI result.');
    results.push({ provider: providerName, status: 'PASS', summary: response.summary });
  });

  return { results: results };
}

function listFileNamesInFolder_(folder) {
  const iter = folder.getFiles();
  const names = [];
  while (iter.hasNext()) {
    names.push(iter.next().getName());
  }
  return names;
}

function findFileByName_(folder, name) {
  const iter = folder.getFilesByName(name);
  return iter.hasNext() ? iter.next() : null;
}

function trashFilesByName_(folder, names) {
  const wanted = {};
  names.forEach(name => { wanted[name] = true; });

  const iter = folder.getFiles();
  while (iter.hasNext()) {
    const file = iter.next();
    if (wanted[file.getName()]) {
      file.setTrashed(true);
    }
  }
}

function assertTrue_(condition, message) {
  if (!condition) {
    throw new Error(message);
  }
}

function assertEquals_(expected, actual, message) {
  if (expected !== actual) {
    throw new Error(message + ' Expected: ' + expected + ' Actual: ' + actual);
  }
}
