/**
 * GmailLabelManager.gs
 * Helpers for creating and applying project Gmail labels.
 */

const GmailLabelManager = (() => {

  const ROOT_LABEL_NAME = '-Projects';

  function normaliseProjectCode(projectCode) {
    return String(projectCode || '').trim().toUpperCase();
  }

  function buildProjectLabelName(project) {
    const code = normaliseProjectCode(project && project.code);
    const name = String((project && project.name) || '').trim();
    if (!code) return ROOT_LABEL_NAME;
    return ROOT_LABEL_NAME + '/' + code + (name ? ' - ' + name : '');
  }

  function ensureProjectLabels(projects) {
    const list = Array.isArray(projects) ? projects : [];
    ensureLabel_(ROOT_LABEL_NAME);

    return list.map(project => {
      const labelName = buildProjectLabelName(project);
      ensureLabel_(labelName);
      return {
        code: normaliseProjectCode(project && project.code),
        labelName: labelName,
      };
    });
  }

  function ensureLabel_(labelName) {
    const name = String(labelName || '').trim();
    if (!name) return null;

    let label = GmailApp.getUserLabelByName(name);
    if (!label) {
      label = GmailApp.createLabel(name);
    }
    return label;
  }

  function ensureThreadHasProjectLabel(thread, project) {
    const labelName = buildProjectLabelName(project);
    if (!labelName) return;

    const labels = thread.getLabels();
    for (const label of labels) {
      if (String(label.getName() || '').trim().toUpperCase() === labelName.toUpperCase()) {
        return;
      }
    }

    const label = ensureLabel_(labelName);
    if (!label) return;

    thread.addLabel(label);
    logFlow(3, 'Label added: ' + labelName);
  }

  return {
    ROOT_LABEL_NAME,
    buildProjectLabelName,
    ensureProjectLabels,
    ensureThreadHasProjectLabel,
  };

})();
