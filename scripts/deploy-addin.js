const path = require("path");
const os = require("os");
const packageTools = require("./addin-package.cjs");

try {
  const source = path.resolve(__dirname, "../dist");
  packageTools.seal(source);
  if (process.platform === "darwin") {
    const target = path.join(os.homedir(), "Library/Application Support/MailNotes/Addin");
    packageTools.deploy(source, target);
    console.log("MailNotes Add-in installiert: " + target);
  }
  if (process.env.MAILNOTES_AGENT_ADDIN) {
    packageTools.deploy(source, process.env.MAILNOTES_AGENT_ADDIN);
    console.log("MailNotes Agent-Paket aktualisiert: " + process.env.MAILNOTES_AGENT_ADDIN);
  }
} catch (error) {
  console.error("MailNotes Build/Deployment: " + error.message);
  process.exitCode = 1;
}
