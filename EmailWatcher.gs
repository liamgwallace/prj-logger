/**
 * EmailWatcher.gs
 * Small helper for Gmail polling so search logic stays separate from
 * project-specific processing.
 */

const EmailWatcher = (() => {

  function buildProjectSubjectQuery(projectCode, sinceMinutesAgo, sinceDate) {
    const code = String(projectCode || '').trim().toUpperCase();
    let query = 'subject:"' + code + '"';

    if (sinceMinutesAgo !== undefined && sinceMinutesAgo !== null && sinceDate !== undefined && sinceDate !== null) {
      throw new Error('[EmailWatcher] sinceMinutesAgo and sinceDate cannot be used together.');
    }

    if (sinceMinutesAgo !== undefined && sinceMinutesAgo !== null) {
      const mins = Number(sinceMinutesAgo);
      if (isNaN(mins) || mins <= 0) {
        throw new Error('[EmailWatcher] sinceMinutesAgo must be a positive number.');
      }
      const after = Math.floor((Date.now() - mins * 60 * 1000) / 1000);
      query += ' after:' + after;
    }

    if (sinceDate !== undefined && sinceDate !== null) {
      const cutoff = sinceDate instanceof Date ? sinceDate : new Date(sinceDate);
      if (isNaN(cutoff.getTime())) {
        throw new Error('[EmailWatcher] sinceDate could not be parsed as a valid date.');
      }
      query += ' after:' + Math.floor(cutoff.getTime() / 1000);
    }

    return query;
  }

  function buildProjectLabelQuery(projectLabelName) {
    const labelName = String(projectLabelName || '').trim();
    if (!labelName) {
      throw new Error('[EmailWatcher] projectLabelName is required.');
    }

    return 'label:"' + labelName + '"';
  }

  function searchProjectSubjectThreads(options) {
    const opts = options || {};

    if (!opts.projectCode) {
      throw new Error('[EmailWatcher] projectCode is required.');
    }

    const query = buildProjectSubjectQuery(opts.projectCode, opts.sinceMinutesAgo, opts.sinceDate);
    const threads = GmailApp.search(query);

    return { query, threads };
  }

  function searchProjectLabelThreads(options) {
    const opts = options || {};

    if (!opts.projectLabelName) {
      throw new Error('[EmailWatcher] projectLabelName is required.');
    }

    const query = buildProjectLabelQuery(opts.projectLabelName);
    const label = GmailApp.getUserLabelByName(String(opts.projectLabelName || '').trim());
    const threads = label ? label.getThreads() : [];

    return { query, threads };
  }

  function searchProjectThreads(options) {
    return searchProjectSubjectThreads(options);
  }

  return {
    buildProjectSubjectQuery,
    buildProjectLabelQuery,
    searchProjectSubjectThreads,
    searchProjectLabelThreads,
    searchProjectThreads,
  };

})();
