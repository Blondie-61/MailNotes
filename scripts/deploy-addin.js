const path = require("path");
const os = require("os");
const packageTools = require("./addin-package.cjs");

try {
  if (process.platform === "darwin" && process.env.MAILNOTES_AGENT_ADDIN) {
    const installedApp = path.join(os.homedir(), "Library/Application Support/MailNotes/Agent/MailNotesAgent.app").toLowerCase();
    const target = path.resolve(process.env.MAILNOTES_AGENT_ADDIN).toLowerCase();
    if (target === installedApp || target.startsWith(installedApp + path.sep)) {
      throw new Error("Das installierte Mac-App-Paket nur ueber die Agent-Bereitstellung aktualisieren. Fuer Add-in-Updates MAILNOTES_AGENT_ADDIN weglassen; das Live-Add-in wird automatisch aktualisiert.");
    }
  }
  const source = path.resolve(__dirname, "../dist");
  packageTools.seal(source);
  if (process.platform === "darwin" && process.env.MAILNOTES_SKIP_DEPLOY !== "1") {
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
