// ProjectProcessor.gs
// Depends on FolderWatcher.gs, EmailWatcher.gs, and GmailLabelManager.gs being present in the same Apps Script project.

const SETTINGS = {
  TRIGGER_INTERVAL_MINUTES: 60,

  MASTER_SHEET_ID: '1LREGXVihJDtRSn4Q8gZrzui7VYfDyuFFaO7sShj4Fb0',
  PROJECTS_TAB_NAME: 'Projects',
  LOGS_TAB_NAME: 'Logs',
  MONITOR_FOLDER_ID: '18I5jgqveaddmDFKLr050QvU_YTCuniwP',

  PRJ_CODE_PATTERN: /PRJ-\d{3}/i,

  GEMINI_API_BASE_URL: 'https://generativelanguage.googleapis.com/v1beta',
  //gemini-2.5-flash 
  //gemini-3-flash-preview,
  GEMINI_MODEL: 'gemini-2.5-flash-lite', 
  GEMINI_API_KEY_PROPERTY: 'AI_GEMINI_API_KEY',
  GEMINI_MAX_RETRIES: 3,
  GEMINI_RETRY_BASE_DELAY_MS: 1000,
  GEMINI_CALL_SPACING_MS: 250,
  GROQ_API_BASE_URL: 'https://api.groq.com/openai/v1',
  GROQ_MODEL: 'llama-3.1-8b-instant',
  GROQ_API_KEY_PROPERTY: 'AI_GROQ_API_KEY',
  OWNER_EMAIL: 'liam.wallace@supercritical.solutions',

  EMAIL_SCAN_ENABLED: true,
  AI_PROCESSING_ENABLED: true,
  PROJECT_FOLDER_SCAN_ENABLED: true,
  MONITOR_FOLDER_SCAN_ENABLED: true,

  BACKFILL_EMAIL_LIMIT: 10,
  BACKFILL_FILE_LIMIT: 10,
  BACKFILL_MONITOR_FILE_LIMIT: 25,

  LOG_SUBJECT_CLIP: 20,
  LOG_FILE_CLIP: 30,
  LOG_AI_CLIP: 50,

  CHECKPOINT_SCOPE: 'script',
  CHECKPOINT_PREFIX: 'pi_checkpoint_',
  LOCK_WAIT_MS: 30000,

  SKIP_CONTENT_MIME_TYPES: [
    'application/zip',
    'application/octet-stream',
    'image/jpeg',
    'image/png',
    'image/gif',
    'image/webp',
    'video/mp4',
    'audio/mpeg',
  ],

  OFFICE_EXPORT_MIME_TYPES: {
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'application/vnd.google-apps.document',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'application/vnd.google-apps.spreadsheet',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'application/vnd.google-apps.presentation',
  },
};

const LOG_COLS = {
  TIMESTAMP: 0,
  PROJECT_CODE: 1,
  SOURCE_TYPE: 2,
  ITEM_ID: 3,
  THREAD_ID: 4,
  TITLE: 5,
  DATE: 6,
  PARTICIPANTS: 7,
  FROM: 8,
  TO: 9,
  SUMMARY: 10,
  DECISIONS: 11,
  ACTIONS: 12,
  ATTACHMENTS: 13,
  LINK: 14,
};
const LOG_COL_COUNT = 15;

function runProjectProcessor() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(SETTINGS.LOCK_WAIT_MS)) {
    Logger.log('[PI] Another run is already active. Skipping this execution.');
    return;
  }

  try {
    const runStartedAt = new Date();
    logFlow(0, 'Run started');

    const projects = loadProjects();
    if (!projects.length) {
      Logger.log('[PI] No projects found in Projects tab.');
      return;
    }

    const projectLabels = GmailLabelManager.ensureProjectLabels(projects);
    logFlow(0, 'Project labels synced: ' + projectLabels.length);

    const loggedItemIds = loadLoggedItemIds();
    const ownerEmail = getConfiguredOwnerEmail();
    const projectLookup = buildProjectLookup(projects);

    processMeetingNotesMonitorFolder(projectLookup, runStartedAt);

    for (const project of projects) {
      logFlow(0, 'Project ' + project.code);
      processProjectEmails(project, loggedItemIds, ownerEmail, runStartedAt);
      processProjectFiles(project, loggedItemIds, runStartedAt);
    }

    logFlow(0, 'Run complete');
  } catch (e) {
    Logger.log('[PI] Fatal error: ' + e.message + '\n' + e.stack);
  } finally {
    lock.releaseLock();
  }
}

function loadProjects() {
  const sheet = getSheet(SETTINGS.PROJECTS_TAB_NAME);
  const data = sheet.getDataRange().getValues();
  const projects = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const code = String(row[0]).trim();
    if (!code || !SETTINGS.PRJ_CODE_PATTERN.test(code)) continue;

    projects.push({
      code: code.toUpperCase(),
      name: String(row[1]).trim(),
      description: String(row[2]).trim(),
      rootFolderUrl: String(row[3]).trim(),
      attachFolderUrl: String(row[4]).trim(),
      meetingFolderUrl: String(row[5]).trim(),
    });
  }

  return projects;
}

function folderIdFromUrl(url) {
  if (!url) return null;
  const m = url.match(/folders\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : null;
}

function loadLoggedItemIds() {
  const sheet = getSheet(SETTINGS.LOGS_TAB_NAME);
  const data = sheet.getDataRange().getValues();

  const files = new Set();
  const emailThreads = {};
  const fileRowMap = {};

  for (let i = 1; i < data.length; i++) {
    const sourceType = String(data[i][LOG_COLS.SOURCE_TYPE]).trim();
    const itemId = String(data[i][LOG_COLS.ITEM_ID]).trim();
    if (!itemId) continue;

    if (sourceType === 'Email') {
      const threadId = String(data[i][LOG_COLS.THREAD_ID]).trim();
      if (threadId) {
        emailThreads[threadId] = {
          rowNumber: i + 1,
          itemId: itemId,
        };
      }
    } else {
      files.add(itemId);
      fileRowMap[itemId] = i + 1;
    }
  }

  return { files, emailThreads, fileRowMap };
}

function appendLogRow(rowData) {
  const sheet = getSheet(SETTINGS.LOGS_TAB_NAME);
  sheet.appendRow(rowData);
  return sheet.getLastRow();
}

function overwriteLogRow(rowNumber, rowData) {
  getSheet(SETTINGS.LOGS_TAB_NAME).getRange(rowNumber, 1, 1, LOG_COL_COUNT).setValues([rowData]);
}

function buildLogRow(entry) {
  return [
    new Date(),
    normalizeSheetText_(entry.projectCode),
    normalizeSheetText_(entry.sourceType),
    normalizeSheetText_(entry.itemId),
    normalizeSheetText_(entry.threadId),
    normalizeSheetText_(entry.title),
    normalizeSheetText_(entry.date),
    normalizeSheetText_(entry.participants),
    normalizeSheetText_(entry.from),
    normalizeSheetText_(entry.to),
    normalizeSheetText_(entry.summary),
    normalizeSheetText_(entry.decisions),
    normalizeSheetText_(entry.actions),
    normalizeSheetText_(entry.attachments),
    normalizeSheetText_(entry.link),
  ];
}

function normalizeSheetText_(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value;
  if (Array.isArray(value)) {
    return value
      .map(item => normalizeSheetText_(item))
      .filter(Boolean)
      .join('\n');
  }
  if (typeof value === 'object') return JSON.stringify(value);
  return String(value);
}

function processProjectFiles(project, loggedItemIds, runStartedAt) {
  if (!isProjectFolderScanEnabled()) {
    logFlow(1, 'Files [disabled]');
    return;
  }

  logFlow(1, 'Files');

  const rootFolderId = folderIdFromUrl(project.rootFolderUrl);
  const meetingFolderId = folderIdFromUrl(project.meetingFolderUrl);
  if (!rootFolderId) {
    Logger.log('[PI] ' + project.code + ' - root folder URL missing, skipping files.');
    return;
  }

  const checkpoint = getCheckpoint(project.code, 'files');
  const watcherOptions = {
    folderId: rootFolderId,
    recurse: true,
    writeState: false,
  };

  if (checkpoint) {
    watcherOptions.sinceDate = checkpoint;
  }

  const result = FolderWatcher.check(watcherOptions);
  if (result.error) {
    Logger.log('[PI] FolderWatcher error for ' + project.code + ': ' + result.error);
    return;
  }

  let filesToProcess = [...result.created, ...result.updated];
  if (!checkpoint) {
    filesToProcess.sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));
    filesToProcess = filesToProcess.slice(0, SETTINGS.BACKFILL_FILE_LIMIT);
    logFlow(2, 'First run cap: ' + filesToProcess.length + ' file(s)');
  }

  logFlow(2, 'Found ' + filesToProcess.length + ' file(s) to process');

  let hadErrors = false;
  for (const fileRecord of filesToProcess) {
    try {
      processOneFile(fileRecord, project, meetingFolderId, loggedItemIds);
    } catch (e) {
      hadErrors = true;
      Logger.log('[PI] Error processing file ' + fileRecord.name + ': ' + e.message);
    }
  }

  if (!hadErrors) {
    setCheckpoint(project.code, 'files', runStartedAt);
  }
}

function processMeetingNotesMonitorFolder(projectLookup, runStartedAt) {
  if (!isMonitorFolderScanEnabled()) {
    logFlow(0, 'Meeting Notes Monitor Folder [disabled]');
    return;
  }

  const monitorFolderId = String(SETTINGS.MONITOR_FOLDER_ID || '').trim();
  if (!monitorFolderId) {
    logFlow(0, 'Meeting Notes Monitor Folder [not configured]');
    return;
  }

  logFlow(0, 'Meeting Notes Monitor Folder');

  const checkpoint = getCheckpoint('global', 'monitor');
  const watcherOptions = {
    folderId: monitorFolderId,
    recurse: true,
    writeState: false,
  };

  if (checkpoint) {
    watcherOptions.sinceDate = checkpoint;
  }

  const result = FolderWatcher.check(watcherOptions);
  if (result.error) {
    Logger.log('[PI] FolderWatcher error for meeting notes monitor folder: ' + result.error);
    return;
  }

  let filesToCheck = [...result.created, ...result.updated].filter(record => !record.isFolder);
  if (!checkpoint) {
    filesToCheck.sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));
    filesToCheck = filesToCheck.slice(0, SETTINGS.BACKFILL_MONITOR_FILE_LIMIT);
    logFlow(1, 'First run cap: ' + filesToCheck.length + ' file(s)');
  }

  logFlow(1, 'Found ' + filesToCheck.length + ' file(s) to inspect');

  let hadErrors = false;
  for (const fileRecord of filesToCheck) {
    try {
      moveMonitoredFileToProjectMeetingFolder(fileRecord, projectLookup);
    } catch (e) {
      hadErrors = true;
      Logger.log('[PI] Error routing monitored file ' + fileRecord.name + ': ' + e.message);
    }
  }

  if (!hadErrors) {
    setCheckpoint('global', 'monitor', runStartedAt);
  }
}

function moveMonitoredFileToProjectMeetingFolder(fileRecord, projectLookup) {
  logFlow(1, 'Inspect: ' + clipText(fileRecord.name, SETTINGS.LOG_FILE_CLIP));

  const projectCode = extractProjectCodeFromFileName(fileRecord.name);
  if (!projectCode) {
    logFlow(2, 'No PRJ code in file name');
    return;
  }

  const project = projectLookup[projectCode];
  if (!project) {
    logFlow(2, 'Unknown project code: ' + projectCode);
    return;
  }

  const meetingFolderId = folderIdFromUrl(project.meetingFolderUrl);
  if (!meetingFolderId) {
    logFlow(2, 'Meeting folder missing for ' + projectCode);
    return;
  }

  const file = DriveApp.getFileById(fileRecord.id);
  const targetFolder = DriveApp.getFolderById(meetingFolderId);
  const currentParents = file.getParents();
  while (currentParents.hasNext()) {
    if (currentParents.next().getId() === meetingFolderId) {
      logFlow(2, 'Already in meeting folder for ' + projectCode);
      return;
    }
  }

  file.moveTo(targetFolder);
  logFlow(2, 'Moved to meeting folder for ' + projectCode);
}

function processOneFile(fileRecord, project, meetingFolderId, loggedItemIds) {
  const isMeeting = isMeetingFile(fileRecord, meetingFolderId);
  const sourceType = isMeeting ? 'Meeting' : 'File';

  logFlow(2, sourceType + ': ' + clipText(fileRecord.name, SETTINGS.LOG_FILE_CLIP));
  logFlow(3, 'Reading content');

  const content = extractFileContent(fileRecord.id, fileRecord.mimeType);
  const prompt = isMeeting
    ? buildMeetingPrompt(fileRecord.name, content)
    : buildFilePrompt(fileRecord.name, content);
   const aiResult = callAi(prompt, { indent: 3 });

  const row = buildLogRow({
    projectCode: project.code,
    sourceType: sourceType,
    itemId: fileRecord.id,
    threadId: '',
    title: fileRecord.name,
    date: fileRecord.updatedAt,
    participants: isMeeting ? (aiResult.participants || '') : '',
    from: '',
    to: '',
    summary: aiResult.summary || '',
    decisions: Array.isArray(aiResult.decisions) ? aiResult.decisions.join('\n') : '',
    actions: isMeeting ? formatActions(aiResult.actions) : '',
    attachments: '',
    link: fileRecord.url,
  });

  if (loggedItemIds.fileRowMap[fileRecord.id]) {
    overwriteLogRow(loggedItemIds.fileRowMap[fileRecord.id], row);
    logFlow(3, 'Log updated');
    return;
  }

  appendLogRow(row);
  refreshLoggedFileIndex(fileRecord.id, loggedItemIds);
  logFlow(3, 'Log added');
}

function extractFileContent(fileId, mimeType) {
  if (SETTINGS.SKIP_CONTENT_MIME_TYPES.includes(mimeType)) {
    return '[Binary file - no text content extracted]';
  }

  try {
    if (mimeType === 'application/vnd.google-apps.document') {
      return exportGoogleFileContent('document', fileId, 'txt');
    }
    if (mimeType === 'application/vnd.google-apps.spreadsheet') {
      return exportGoogleFileContent('spreadsheets', fileId, 'csv');
    }
    if (mimeType === 'application/vnd.google-apps.presentation') {
      return exportGoogleFileContent('presentation', fileId, 'txt');
    }
    if (mimeType === 'text/plain' || mimeType === 'text/csv') {
      return DriveApp.getFileById(fileId).getBlob().getDataAsString().substring(0, 12000);
    }
    if (mimeType === 'application/pdf') {
      return '[PDF file - text extraction not available in this environment]';
    }
    if (SETTINGS.OFFICE_EXPORT_MIME_TYPES[mimeType]) {
      return extractOfficeDocumentContent(fileId, mimeType);
    }

    return '[Unsupported file type: ' + mimeType + ']';
  } catch (e) {
    Logger.log('[PI] Could not extract content from ' + fileId + ': ' + e.message);
    return '[Content extraction failed: ' + e.message + ']';
  }
}

function exportGoogleFileContent(kind, fileId, format) {
  let url;
  if (kind === 'document') {
    url = 'https://docs.google.com/document/d/' + fileId + '/export?format=' + format;
  } else if (kind === 'spreadsheets') {
    url = 'https://docs.google.com/spreadsheets/d/' + fileId + '/export?format=' + format;
  } else if (kind === 'presentation') {
    url = 'https://docs.google.com/presentation/d/' + fileId + '/export/' + format;
  } else {
    throw new Error('Unsupported Google file export kind: ' + kind);
  }

  const resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
  });
  return resp.getContentText().substring(0, 12000);
}

function extractOfficeDocumentContent(fileId, mimeType) {
  if (typeof Drive === 'undefined' || !Drive.Files || !Drive.Files.copy) {
    return '[Office document requires Advanced Drive service for text extraction]';
  }

  let convertedId = null;
  try {
    const converted = Drive.Files.copy(
      { title: 'PI_TEMP_' + fileId, mimeType: SETTINGS.OFFICE_EXPORT_MIME_TYPES[mimeType] },
      fileId,
      { convert: true }
    );
    convertedId = converted.id;

    if (converted.mimeType === 'application/vnd.google-apps.document') {
      return exportGoogleFileContent('document', convertedId, 'txt');
    }
    if (converted.mimeType === 'application/vnd.google-apps.spreadsheet') {
      return exportGoogleFileContent('spreadsheets', convertedId, 'csv');
    }
    if (converted.mimeType === 'application/vnd.google-apps.presentation') {
      return exportGoogleFileContent('presentation', convertedId, 'txt');
    }

    return '[Office conversion succeeded but export is unsupported: ' + converted.mimeType + ']';
  } finally {
    if (convertedId) {
      try {
        Drive.Files.trash(convertedId);
      } catch (e) {
        Logger.log('[PI] Failed to trash temp converted file ' + convertedId + ': ' + e.message);
      }
    }
  }
}

function processProjectEmails(project, loggedItemIds, ownerEmail, runStartedAt) {
  if (!isEmailScanEnabled()) {
    logFlow(1, 'Emails [disabled]');
    return;
  }

  logFlow(1, 'Emails');

  const checkpoint = getCheckpoint(project.code, 'emails');
  const watcherOptions = {
    projectCode: project.code,
    projectLabelName: GmailLabelManager.buildProjectLabelName(project),
  };
  if (checkpoint) {
    watcherOptions.sinceDate = checkpoint;
  }

  let result;
  try {
    const subjectResult = EmailWatcher.searchProjectSubjectThreads(watcherOptions);
    const labelResult = EmailWatcher.searchProjectLabelThreads({
      projectLabelName: watcherOptions.projectLabelName,
    });

    let subjectThreads = subjectResult.threads;
    if (!checkpoint) {
      subjectThreads = subjectThreads
        .slice()
        .sort((a, b) => new Date(getThreadLatestMessageDate_(b)) - new Date(getThreadLatestMessageDate_(a)))
        .slice(0, SETTINGS.BACKFILL_EMAIL_LIMIT);
    }

    const merged = mergeThreadsByIdWithSources_([
      { source: 'subject', threads: subjectThreads },
      { source: 'label', threads: labelResult.threads },
    ]);

    result = {
      subjectQuery: subjectResult.query,
      labelQuery: labelResult.query,
      threads: merged.threads,
      threadSources: merged.threadSources,
      subjectThreadCount: subjectThreads.length,
      labelThreadCount: labelResult.threads.length,
    };
  } catch (e) {
    Logger.log('[PI] Gmail search failed for ' + project.code + ': ' + e.message);
    return;
  }

  const threads = result.threads;
  logFlow(2, 'Subject search: ' + result.subjectQuery + ' (' + result.subjectThreadCount + ' thread(s))');
  logFlow(2, 'Label search: ' + result.labelQuery + ' (' + result.labelThreadCount + ' thread(s))');
  logFlow(2, 'Found ' + threads.length + ' thread(s)');

  const sourceSummary = summarizeThreadSources_(result.threadSources);
  if (sourceSummary) {
    logFlow(2, 'Discovery sources: ' + sourceSummary);
  }

  let hadErrors = false;
  let skippedThreadCount = 0;
  for (const thread of threads) {
    try {
      const processedCount = processThreadEmails(thread, project, loggedItemIds.emailThreads, ownerEmail);
      if (!processedCount) {
        skippedThreadCount++;
      }
    } catch (e) {
      hadErrors = true;
      Logger.log('[PI] Error processing email thread ' + thread.getId() + ': ' + e.message);
    }
  }

  if (skippedThreadCount > 0) {
    logFlow(2, 'Skipped ' + skippedThreadCount + ' already processed thread(s)');
  }

  if (!hadErrors) {
    setCheckpoint(project.code, 'emails', runStartedAt);
  }
}

function processThreadEmails(thread, project, loggedEmailThreads, ownerEmail) {
  const messages = thread.getMessages();
  if (!messages.length) {
    logFlow(2, 'Thread has no messages');
    return 0;
  }

  const latestMessageIndex = messages.length - 1;
  const latestMessage = messages[latestMessageIndex];
  const threadId = thread.getId();
  const latestMessageId = latestMessage.getId();
  const existingEntry = loggedEmailThreads[threadId];

  if (existingEntry && existingEntry.itemId === latestMessageId) {
    return 0;
  }

  processOneEmailThread_(thread, messages, latestMessageIndex, latestMessage, project, ownerEmail, loggedEmailThreads, existingEntry, latestMessageId);

  const processedCount = 1;
  if (processedCount > 0) {
    GmailLabelManager.ensureThreadHasProjectLabel(thread, project);
  } else {
    // Intentionally quiet; caller summarizes skipped threads.
  }

  return processedCount;
}

function processOneEmailThread_(thread, messages, messageIndex, message, project, ownerEmail, loggedEmailThreads, existingEntry, latestMessageId) {
  const threadId = thread.getId();
  const fromRaw = message.getFrom();
  const toRaw = message.getTo();
  const ccRaw = message.getCc() || '';
  const subject = message.getSubject();
  const body = message.getPlainBody().substring(0, 10000);
  const date = message.getDate();
  const isInbound = detectInboundEmail(fromRaw, ownerEmail);

  logFlow(2, 'Email thread: ' + clipText(subject, SETTINGS.LOG_SUBJECT_CLIP));
  logFlow(3, isInbound === null ? 'Direction unknown' : (isInbound ? 'Inbound email' : 'Outbound email'));

  const allPeople = buildEmailParticipants_(fromRaw, toRaw, ccRaw);
  const threadContext = buildEmailThreadContext_(messages, messageIndex);
  const prompt = buildEmailPrompt(subject, fromRaw, toRaw, ccRaw, date, body, threadContext);
  const aiResult = callAi(prompt, { indent: 3 });

  let attachmentLinks = '';
  if (isInbound === true) {
    logFlow(3, 'Saving attachments');
    attachmentLinks = saveAttachments(message, project);
    logFlow(3, attachmentLinks ? 'Attachments saved' : 'No attachments saved');
  }

  const row = buildLogRow({
    projectCode: project.code,
    sourceType: 'Email',
    itemId: latestMessageId,
    threadId: threadId,
    title: subject,
    date: date.toISOString(),
    participants: allPeople,
    from: fromRaw,
    to: toRaw,
    summary: aiResult.summary || '',
    decisions: Array.isArray(aiResult.decisions) ? aiResult.decisions.join('\n') : '',
    actions: formatActions(aiResult.actions),
    attachments: attachmentLinks,
    link: 'https://mail.google.com/mail/u/0/#all/' + threadId,
  });

  if (existingEntry && existingEntry.rowNumber) {
    overwriteLogRow(existingEntry.rowNumber, row);
    loggedEmailThreads[threadId] = {
      rowNumber: existingEntry.rowNumber,
      itemId: latestMessageId,
    };
    logFlow(3, 'Log updated');
  } else {
    const rowNumber = appendLogRow(row);
    loggedEmailThreads[threadId] = {
      rowNumber: rowNumber,
      itemId: latestMessageId,
    };
    logFlow(3, 'Log added');
  }

  const spacingMs = Math.max(0, Number(SETTINGS.GEMINI_CALL_SPACING_MS || 0));
  if (spacingMs > 0) {
    Utilities.sleep(spacingMs);
  }
}

function getLatestMessageInThread_(thread) {
  const messages = thread.getMessages();
  return messages.length ? messages[messages.length - 1] : null;
}

function getThreadLatestMessageDate_(thread) {
  const message = getLatestMessageInThread_(thread);
  return message ? message.getDate() : new Date(0);
}

function mergeThreadsByIdWithSources_(groups) {
  const merged = {};
  const threadSources = {};

  for (const group of (groups || [])) {
    const source = String(group && group.source || 'unknown').trim() || 'unknown';
    const threads = (group && group.threads) || [];
    for (const thread of threads) {
      const threadId = thread.getId();
      merged[threadId] = thread;
      threadSources[threadId] = threadSources[threadId] || [];
      if (threadSources[threadId].indexOf(source) === -1) {
        threadSources[threadId].push(source);
      }
    }
  }

  return {
    threads: Object.keys(merged).map(id => merged[id]),
    threadSources: threadSources,
  };
}

function buildEmailThreadContext_(messages, latestMessageIndex) {
  const parts = [];

  for (let i = 0; i <= latestMessageIndex; i++) {
    const message = messages[i];
    parts.push([
      'Message ' + (i + 1) + (i === latestMessageIndex ? ' [LATEST]' : ''),
      'From: ' + message.getFrom(),
      'To: ' + message.getTo(),
      'Cc: ' + (message.getCc() || ''),
      'Date: ' + message.getDate().toISOString(),
      'Subject: ' + message.getSubject(),
      'Body:',
      clipText(message.getPlainBody(), 4000) || '[No plain-text body]',
    ].join('\n'));
  }

  return clipText(parts.join('\n\n---\n\n'), 16000);
}

function saveAttachments(message, project) {
  const attachFolderId = folderIdFromUrl(project.attachFolderUrl);
  if (!attachFolderId) return '';

  const attachments = message.getAttachments();
  if (!attachments.length) return '';

  const saved = [];
  try {
    const folder = DriveApp.getFolderById(attachFolderId);
    for (const att of attachments) {
      const file = folder.createFile(att.copyBlob());
      saved.push(file.getUrl());
    }
  } catch (e) {
    Logger.log('[PI] Failed to save attachments for message ' + message.getId() + ': ' + e.message);
  }

  return saved.join('\n');
}

function buildFilePrompt(fileName, content) {
  return [
    'You are an intelligent document analyst. Analyse the following file and return JSON with exact keys:',
    '"summary", "decisions".',
    '"summary": Do not include introductory phrases like "This document is..." or "The email discusses...". bullet-point style for the summary. Max 5 bullet points, no preamble',
    '"decisions": array of distinct decisions or conclusions.',
    '',
    'File name: ' + fileName,
    '',
    'File content:',
    content,
    '',
    'Return only valid JSON.',
  ].join('\n');
}

function buildMeetingPrompt(fileName, content) {
  return [
    'You are an intelligent meeting analyst. Analyse the following meeting notes and return JSON with exact keys:',
    '"summary", "decisions", "actions", "participants".',
    '"summary": Do not include introductory phrases like "This document is..." or "The email discusses...". bullet-point style for the summary. Max 5 bullet points, no preamble',
    '"decisions": array of distinct decisions reached.',
    '"actions": array of objects with keys "action", "owner", "due_date".',
    '"participants": comma-separated attendees or people mentioned as present.',
    '',
    'Meeting document name: ' + fileName,
    '',
    'Meeting content:',
    content,
    '',
    'Return only valid JSON.',
  ].join('\n');
}

function buildEmailPrompt(subject, from, to, cc, date, body, threadContext) {
  return [
    'You are an intelligent email analyst. Analyse the full email thread below and return JSON with exact keys:',
    '"summary", "decisions", "actions".',
    '"summary": concise summary of the whole thread. Do not include introductory phrases like "The thread discusses...". Use bullet-point style. Max 5 bullet points, no preamble.',
    '"decisions": array of distinct decisions, commitments, or conclusions explicitly stated anywhere in the thread.',
    '"actions": array of objects with keys "action", "owner", "due_date" for unresolved actions explicitly mentioned anywhere in the thread.',
    'Only extract items that are explicitly stated. Do not infer, loosely imply, or invent decisions, actions, owners, or due dates.',
    'Do not extract or infer participants. Participants are derived separately from the email headers.',
    '',
    'Latest message',
    'Subject: ' + subject,
    'From: ' + from,
    'To: ' + to,
    'Cc: ' + cc,
    'Date: ' + date,
    '',
    'Latest message body:',
    body,
    '',
    'Full thread context:',
    threadContext || '[No thread context]',
    '',
    'Return only valid JSON.',
  ].join('\n');
}

function getSheet(tabName) {
  const ss = SpreadsheetApp.openById(SETTINGS.MASTER_SHEET_ID);
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) throw new Error('[PI] Tab not found: ' + tabName);
  return sheet;
}

function buildProjectLookup(projects) {
  return projects.reduce((lookup, project) => {
    lookup[project.code] = project;
    return lookup;
  }, {});
}

function formatActions(actions) {
  if (!Array.isArray(actions) || !actions.length) return '';
  return actions.map(a => {
    const details = [];
    if (a.owner) details.push('Owner: ' + a.owner);
    if (a.due_date) details.push('Due: ' + a.due_date);
    const summary = String(a.action || '').trim();
    if (!summary) return details.join(', ');
    return details.length ? (summary + ' (' + details.join(', ') + ')') : summary;
  }).join('\n');
}

function buildEmailParticipants_(fromRaw, toRaw, ccRaw) {
  const seen = {};
  return [fromRaw, toRaw, ccRaw]
    .reduce((all, raw) => all.concat(splitEmailHeaderValues_(raw)), [])
    .filter(entry => {
      if (!entry) return false;
      const key = extractEmailAddress(entry) || entry.toLowerCase();
      if (seen[key]) return false;
      seen[key] = true;
      return true;
    })
    .join(', ');
}

function splitEmailHeaderValues_(value) {
  const raw = String(value || '').trim();
  if (!raw) return [];

  const parts = [];
  let current = '';
  let inQuotes = false;
  let angleDepth = 0;

  for (let i = 0; i < raw.length; i++) {
    const ch = raw.charAt(i);
    if (ch === '"') inQuotes = !inQuotes;
    if (!inQuotes) {
      if (ch === '<') angleDepth++;
      if (ch === '>' && angleDepth > 0) angleDepth--;
    }

    if (ch === ',' && !inQuotes && angleDepth === 0) {
      if (current.trim()) parts.push(current.trim());
      current = '';
      continue;
    }

    current += ch;
  }

  if (current.trim()) parts.push(current.trim());
  return parts;
}

function getCheckpoint(projectCode, sourceType) {
  const stateKey = buildCheckpointKey(projectCode, sourceType);
  return FolderWatcher.readState(stateKey, SETTINGS.CHECKPOINT_SCOPE).checkpoint || null;
}

function setCheckpoint(projectCode, sourceType, dateValue) {
  const stateKey = buildCheckpointKey(projectCode, sourceType);
  PropertiesService.getScriptProperties().setProperty(
    stateKey,
    JSON.stringify({ checkpoint: new Date(dateValue).toISOString() })
  );
}

function buildCheckpointKey(projectCode, sourceType) {
  return SETTINGS.CHECKPOINT_PREFIX + projectCode.toLowerCase() + '_' + sourceType;
}

function getConfiguredOwnerEmail() {
  return String(SETTINGS.OWNER_EMAIL || '').trim().toLowerCase();
}

function detectInboundEmail(fromRaw, ownerEmail) {
  if (!ownerEmail) return null;
  const sender = extractEmailAddress(fromRaw);
  if (!sender) return null;
  return sender !== ownerEmail;
}

function extractEmailAddress(value) {
  const raw = String(value || '').trim().toLowerCase();
  const match = raw.match(/<([^>]+)>/);
  return (match ? match[1] : raw).trim();
}

function isMeetingFile(fileRecord, meetingFolderId) {
  if (!meetingFolderId || !fileRecord.parentId) return false;
  if (fileRecord.parentId === meetingFolderId) return true;
  return isDescendantFolder(fileRecord.parentId, meetingFolderId);
}

function isDescendantFolder(folderId, ancestorFolderId) {
  try {
    let currentId = folderId;
    while (currentId) {
      if (currentId === ancestorFolderId) return true;
      const parents = DriveApp.getFolderById(currentId).getParents();
      if (!parents.hasNext()) return false;
      currentId = parents.next().getId();
    }
  } catch (e) {
    Logger.log('[PI] Failed to resolve folder ancestry for ' + folderId + ': ' + e.message);
  }
  return false;
}

function refreshLoggedFileIndex(fileId, loggedItemIds) {
  const sheet = getSheet(SETTINGS.LOGS_TAB_NAME);
  loggedItemIds.files.add(fileId);
  loggedItemIds.fileRowMap[fileId] = sheet.getLastRow();
}

function isAiProcessingEnabled() {
  return SETTINGS.AI_PROCESSING_ENABLED === true;
}

function isEmailScanEnabled() {
  return SETTINGS.EMAIL_SCAN_ENABLED === true;
}

function isProjectFolderScanEnabled() {
  return SETTINGS.PROJECT_FOLDER_SCAN_ENABLED === true;
}

function isMonitorFolderScanEnabled() {
  return SETTINGS.MONITOR_FOLDER_SCAN_ENABLED === true;
}

function extractProjectCodeFromFileName(fileName) {
  const match = String(fileName || '').match(SETTINGS.PRJ_CODE_PATTERN);
  return match ? match[0].toUpperCase() : '';
}

function logFlow(indent, message) {
  Logger.log('[PI] ' + '  '.repeat(Math.max(0, indent || 0)) + message);
}

function summarizeThreadSources_(threadSources) {
  const counts = {};
  const ids = threadSources || {};

  Object.keys(ids).forEach(threadId => {
    const sources = Array.isArray(ids[threadId]) ? ids[threadId] : [];
    sources.forEach(source => {
      const key = String(source || 'unknown').trim() || 'unknown';
      counts[key] = (counts[key] || 0) + 1;
    });
  });

  return Object.keys(counts)
    .sort()
    .map(source => source + '=' + counts[source])
    .join(', ');
}

function clipText(text, maxLen) {
  const value = String(text || '').replace(/\s+/g, ' ').trim();
  if (!value) return '';
  if (!maxLen || value.length <= maxLen) return value;
  return value.substring(0, Math.max(0, maxLen - 3)) + '...';
}

function buildAiPreview(parsed, rawText) {
  return clipText(parsed?.summary || rawText || '', SETTINGS.LOG_AI_CLIP);
}

function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'runProjectProcessor')
    .forEach(t => ScriptApp.deleteTrigger(t));

  const intervalMinutes = Number(SETTINGS.TRIGGER_INTERVAL_MINUTES);
  if (isNaN(intervalMinutes) || intervalMinutes <= 0) {
    throw new Error('[PI] TRIGGER_INTERVAL_MINUTES must be a positive number.');
  }

  const triggerBuilder = ScriptApp.newTrigger('runProjectProcessor').timeBased();
  applyTriggerInterval_(triggerBuilder, intervalMinutes).create();

  Logger.log('[PI] Trigger installed: runProjectProcessor every ' + intervalMinutes + ' minute(s).');
}

function applyTriggerInterval_(triggerBuilder, intervalMinutes) {
  const minuteOptions = [1, 5, 10, 15, 30];
  if (minuteOptions.indexOf(intervalMinutes) !== -1) {
    return triggerBuilder.everyMinutes(intervalMinutes);
  }

  const hourMap = {
    60: 1,
    120: 2,
    240: 4,
    360: 6,
    480: 8,
    720: 12,
  };
  if (hourMap[intervalMinutes]) {
    return triggerBuilder.everyHours(hourMap[intervalMinutes]);
  }

  if (intervalMinutes === 1440) {
    return triggerBuilder.everyDays(1);
  }

  throw new Error(
    '[PI] Unsupported TRIGGER_INTERVAL_MINUTES value: ' + intervalMinutes +
    '. Use one of 1, 5, 10, 15, 30, 60, 120, 240, 360, 480, 720, or 1440.'
  );
}

function storeApiKey(providerName, apiKey) {
  let provider = providerName;
  let key = apiKey;

  if (apiKey === undefined) {
    provider = 'Gemini';
    key = providerName;
  }

  provider = String(provider || 'Gemini').trim();
  key = String(key || '').trim();

  if (!provider) {
    throw new Error('storeApiKey(providerName, apiKey) requires a provider name.');
  }

  if (!key) {
    throw new Error(
      'storeApiKey(providerName, apiKey) requires an API key value. ' +
      'Use storeGeminiApiKey() or storeGroqApiKey(), or call storeApiKey("' + provider + '", "your-key").'
    );
  }

  const propertyName = getAiProviderApiKeyPropertyName_(provider);
  if (!propertyName) {
    throw new Error('Unknown AI provider: ' + provider);
  }

  PropertiesService.getScriptProperties().setProperty(propertyName, key);
  Logger.log('[PI] ' + provider + ' API key stored in Script Properties.');
}

function storeGeminiApiKey() {
  return promptAndStoreApiKey_('Gemini');
}

function storeGroqApiKey() {
  return promptAndStoreApiKey_('Groq');
}

function promptAndStoreApiKey_(providerName) {
  const provider = String(providerName || '').trim();
  if (!provider) {
    throw new Error('providerName is required.');
  }

  if (!canPromptForInput_()) {
    throw new Error('This project is not bound to a spreadsheet UI. Use registerAiApiKeyProperties() and set Script Properties manually.');
  }

  const key = promptForApiKey_(provider);
  if (!key) {
    Logger.log('[PI] ' + provider + ' API key was not saved.');
    return false;
  }

  storeApiKey(provider, key);
  return true;
}

function promptForApiKey_(providerName) {
  const title = providerName + ' API Key';
  const message = 'Paste your ' + providerName + ' API key:';

  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(title, message, ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) {
    return '';
  }

  return String(response.getResponseText() || '').trim();
}

function canPromptForInput_() {
  try {
    SpreadsheetApp.getUi();
    return true;
  } catch (e) {
    return false;
  }
}

function registerAiApiKeyProperties() {
  const properties = PropertiesService.getScriptProperties();
  const keys = [
    SETTINGS.GEMINI_API_KEY_PROPERTY,
    SETTINGS.GROQ_API_KEY_PROPERTY,
  ];

  keys.forEach(key => {
    if (key && !properties.getProperty(key)) {
      properties.setProperty(key, '');
    }
  });

  Logger.log('[PI] Registered AI API key properties: ' + keys.join(', '));
  return keys;
}
