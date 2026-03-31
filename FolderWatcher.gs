/**
 * FolderWatcher.gs
 * ─────────────────────────────────────────────────────────────────────────────
 * INPUTS  (FolderWatcher.check options)
 *
 *   folderId        {string}      Required. Google Drive folder ID to watch.
 *   recurse         {boolean}     Default: false. Walk all subfolders.
 *   includeFolders  {boolean}     Default: false. Include folder nodes in results.
 *   stateKey        {string}      Default: 'folderWatcher_<folderId>'.
 *   stateScope      {string}      Default: 'script'. 'script' | 'user' | 'document'
 *   state           {object}      Optional. Pass state in directly (e.g. from Supabase).
 *   writeState      {boolean}     Default: true. Set false to suppress auto-save.
 *   sinceMinutesAgo {number}      Optional. Time-window mode — no state read/written.
 *   sinceDate       {Date|string} Optional. Explicit cutoff. Mutually exclusive with sinceMinutesAgo.
 *
 * OUTPUTS (result object)
 *
 *   created   {FileRecord[]}  New files, or files created within time window.
 *   updated   {FileRecord[]}  Modified files.
 *   deleted   {FileRecord[]}  Gone since last run (state-diff mode only).
 *   unchanged {FileRecord[]}  No changes detected (state-diff mode only).
 *   state     {object|null}   New snapshot. null in time-window mode.
 *   checkedAt {string}        ISO timestamp of this run.
 *   sinceDate {string|null}   Resolved cutoff used in time-window mode, else null.
 *   stateKey  {string|null}   Key used for storage. null in time-window mode.
 *   error     {string|null}   Non-null if something went wrong (does not throw).
 *
 * FileRecord: { id, name, mimeType, createdAt, updatedAt, url, parentId, isFolder }
 */

const FolderWatcher = (() => {

  function getProps(scope) {
    switch ((scope || 'script').toLowerCase()) {
      case 'user':     return PropertiesService.getUserProperties();
      case 'document': return PropertiesService.getDocumentProperties();
      default:         return PropertiesService.getScriptProperties();
    }
  }

  function loadState(key, scope) {
    try {
      const raw = getProps(scope).getProperty(key);
      return raw ? JSON.parse(raw) : {};
    } catch (e) {
      Logger.log('[FolderWatcher] Failed to load state: ' + e.message);
      return {};
    }
  }

  function saveState(key, scope, state) {
    try {
      const serialised = JSON.stringify(state);
      if (serialised.length > 490000) {
        Logger.log('[FolderWatcher] WARNING: state approaching PropertiesService size limit.');
      }
      getProps(scope).setProperty(key, serialised);
    } catch (e) {
      Logger.log('[FolderWatcher] Failed to save state: ' + e.message);
    }
  }

  function fileToRecord(file, parentId, isFolder) {
    return {
      id:        file.getId(),
      name:      file.getName(),
      mimeType:  file.getMimeType(),
      createdAt: file.getDateCreated().toISOString(),
      updatedAt: file.getLastUpdated().toISOString(),
      url:       file.getUrl(),
      parentId:  parentId,
      isFolder:  isFolder || false,
    };
  }

  function scanFolder(folder, recurse, includeFolders, snapshot) {
    const folderId = folder.getId();

    const fileIter = folder.getFiles();
    while (fileIter.hasNext()) {
      const f = fileIter.next();
      snapshot[f.getId()] = fileToRecord(f, folderId, false);
    }

    const folderIter = folder.getFolders();
    while (folderIter.hasNext()) {
      const sub = folderIter.next();
      if (includeFolders) {
        snapshot[sub.getId()] = fileToRecord(sub, folderId, true);
      }
      if (recurse) {
        scanFolder(sub, recurse, includeFolders, snapshot);
      }
    }
  }

  function check(options) {
    const opts = options || {};

    if (!opts.folderId) {
      throw new Error('[FolderWatcher] folderId is required.');
    }

    const folderId       = opts.folderId;
    const recurse        = opts.recurse        !== undefined ? opts.recurse        : false;
    const includeFolders = opts.includeFolders !== undefined ? opts.includeFolders : false;
    const stateScope     = opts.stateScope     || 'script';
    const stateKey       = opts.stateKey       || ('folderWatcher_' + folderId);
    const writeState     = opts.writeState     !== undefined ? opts.writeState     : true;
    const checkedAt      = new Date().toISOString();
    let   errorMsg       = null;

    // ── Resolve time-window cutoff ───────────────────────────────────────────
    let cutoff = null;
    if (opts.sinceMinutesAgo !== undefined && opts.sinceDate !== undefined) {
      throw new Error('[FolderWatcher] sinceMinutesAgo and sinceDate cannot be used together.');
    }
    if (opts.sinceMinutesAgo !== undefined) {
      const mins = Number(opts.sinceMinutesAgo);
      if (isNaN(mins) || mins <= 0) throw new Error('[FolderWatcher] sinceMinutesAgo must be a positive number.');
      cutoff = new Date(Date.now() - mins * 60 * 1000);
    }
    if (opts.sinceDate !== undefined) {
      cutoff = opts.sinceDate instanceof Date ? opts.sinceDate : new Date(opts.sinceDate);
      if (isNaN(cutoff.getTime())) throw new Error('[FolderWatcher] sinceDate could not be parsed as a valid date.');
    }

    const timeWindowMode = cutoff !== null;

    // ── Scan Drive ───────────────────────────────────────────────────────────
    const currentSnapshot = {};
    try {
      const rootFolder = DriveApp.getFolderById(folderId);
      scanFolder(rootFolder, recurse, includeFolders, currentSnapshot);
    } catch (e) {
      errorMsg = 'Failed to scan folder: ' + e.message;
      Logger.log('[FolderWatcher] ' + errorMsg);
    }

    // ── Diff ─────────────────────────────────────────────────────────────────
    const created   = [];
    const updated   = [];
    const unchanged = [];
    const deleted   = [];

    if (timeWindowMode) {
      // Classify purely by Drive timestamps — nothing read from or written to state
      Object.values(currentSnapshot).forEach(record => {
        const fileCreated = new Date(record.createdAt);
        const fileUpdated = new Date(record.updatedAt);
        if (fileCreated >= cutoff) {
          created.push(record);
        } else if (fileUpdated >= cutoff) {
          updated.push(record);
        }
      });

    } else {
      // Compare against stored snapshot
      const previousState = opts.state || loadState(stateKey, stateScope);

      Object.values(currentSnapshot).forEach(record => {
        const prev = previousState[record.id];
        if (!prev) {
          created.push(record);
        } else if (prev.updatedAt !== record.updatedAt) {
          updated.push({ ...record, previousUpdatedAt: prev.updatedAt });
        } else {
          unchanged.push(record);
        }
      });

      Object.keys(previousState).forEach(id => {
        if (!currentSnapshot[id]) deleted.push(previousState[id]);
      });

      if (writeState && !errorMsg) {
        saveState(stateKey, stateScope, currentSnapshot);
      }
    }

    return {
      created,
      updated,
      deleted,
      unchanged,
      state:     timeWindowMode ? null : currentSnapshot,
      checkedAt,
      sinceDate: timeWindowMode ? cutoff.toISOString() : null,
      stateKey:  timeWindowMode ? null : stateKey,
      error:     errorMsg,
    };
  }

  function clearState(stateKey, stateScope) {
    getProps(stateScope || 'script').deleteProperty(stateKey);
    Logger.log('[FolderWatcher] State cleared for key: ' + stateKey);
  }

  function readState(stateKey, stateScope) {
    return loadState(stateKey, stateScope);
  }

  return { check, clearState, readState };

})();


// ─────────────────────────────────────────────────────────────────────────────
// EXAMPLES — delete once you've wired up your own trigger
// ─────────────────────────────────────────────────────────────────────────────

// A) State-diff polling — wire to a time-driven trigger (e.g. every 5 mins)
function exampleWatcherRun() {
  const result = FolderWatcher.check({
    folderId:   'YOUR_FOLDER_ID_HERE',
    recurse:    true,
    stateKey:   'watcher_myFolder',
    stateScope: 'script',
    writeState: true,
  });

  if (result.error) { Logger.log('ERROR: ' + result.error); return; }

  result.created.forEach(f => Logger.log('+ ' + f.name));
  result.updated.forEach(f => Logger.log('~ ' + f.name + ' (was: ' + f.previousUpdatedAt + ')'));
  result.deleted.forEach(f => Logger.log('- ' + f.name));
}

// B) Time-window — ad-hoc query, no state touched
function exampleRecentChanges() {
  const result = FolderWatcher.check({
    folderId:        'YOUR_FOLDER_ID_HERE',
    recurse:         true,
    sinceMinutesAgo: 120,  // last 2 hours
  });

  Logger.log('Since: ' + result.sinceDate);
  result.created.forEach(f => Logger.log('+ ' + f.name));
  result.updated.forEach(f => Logger.log('~ ' + f.name));
}

// C) Time-window with explicit date
function exampleSinceDate() {
  const result = FolderWatcher.check({
    folderId:  'YOUR_FOLDER_ID_HERE',
    recurse:   true,
    sinceDate: '2024-06-01T00:00:00Z',
  });

  [...result.created, ...result.updated].forEach(f => Logger.log(f.name + ' — ' + f.updatedAt));
}

// D) Wipe state and re-baseline on next polling run
function exampleClearState() {
  FolderWatcher.clearState('watcher_myFolder', 'script');
}