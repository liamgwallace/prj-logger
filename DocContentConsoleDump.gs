const DOC_CONTENT_DUMP_FILE_ID = '13xjE_v-OSHZL6eA1wQqRG9ZywjWoxlhXZfxul5CUbMI';

function logStandaloneDocContent() {
  const file = DriveApp.getFileById(DOC_CONTENT_DUMP_FILE_ID);
  const content = extractStandaloneFileContent_(file.getId(), file.getMimeType());
  console.log(content);
  Logger.log(content);
  return content;
}

function extractStandaloneFileContent_(fileId, mimeType) {
  const skipMimeTypes = [
    'application/zip',
    'application/octet-stream',
    'image/jpeg',
    'image/png',
    'image/gif',
    'image/webp',
    'video/mp4',
    'audio/mpeg',
  ];

  if (skipMimeTypes.indexOf(mimeType) !== -1) {
    return '[Binary file - no text content extracted]';
  }

  try {
    if (mimeType === 'application/vnd.google-apps.document') {
      return exportStandaloneGoogleFileContent_('document', fileId, 'txt');
    }
    if (mimeType === 'application/vnd.google-apps.spreadsheet') {
      return exportStandaloneGoogleFileContent_('spreadsheets', fileId, 'csv');
    }
    if (mimeType === 'application/vnd.google-apps.presentation') {
      return exportStandaloneGoogleFileContent_('presentation', fileId, 'txt');
    }
    if (mimeType === 'text/plain' || mimeType === 'text/csv') {
      return DriveApp.getFileById(fileId).getBlob().getDataAsString().substring(0, 12000);
    }
    if (mimeType === 'application/pdf') {
      return '[PDF file - text extraction not available in this environment]';
    }

    return '[Unsupported file type: ' + mimeType + ']';
  } catch (e) {
    return '[Content extraction failed: ' + e.message + ']';
  }
}

function exportStandaloneGoogleFileContent_(kind, fileId, format) {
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

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
  });

  return response.getContentText().substring(0, 12000);
}
