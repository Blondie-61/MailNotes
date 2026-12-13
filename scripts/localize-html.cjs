const german = require("../src/i18n/de.templates.json");

function escapeHtml(text) {
  return text.replace(/[&<>"']/g, character => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
  })[character]);
}

module.exports = function localizeHtml(html) {
  return html.replace(/@@mailnotes:([\w.-]+)@@/g, (placeholder, key) => {
    if (!Object.prototype.hasOwnProperty.call(german, key)) {
      throw new Error(`Missing MailNotes HTML message: ${key}`);
    }
    return escapeHtml(german[key]);
  });
};
