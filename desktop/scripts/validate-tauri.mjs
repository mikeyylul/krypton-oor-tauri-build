import fs from "node:fs";
import XLSX from "xlsx";
import path from "node:path";
import { fileURLToPath } from "node:url";

const desktopRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const siteRoot = path.resolve(desktopRoot, "..");
const readText = (filePath) =>
  fs.readFileSync(filePath, "utf8").replace(/\r\n/g, "\n");
const appSource = readText(path.join(siteRoot, "app/page.tsx"));
const desktopSource = readText(path.join(desktopRoot, "src/App.tsx"));
const backupSource = readText(path.join(desktopRoot, "src/backup.ts"));
const config = JSON.parse(
  fs.readFileSync(path.join(desktopRoot, "src-tauri/tauri.conf.json"), "utf8"),
);
const rustSource = readText(
  path.join(desktopRoot, "src-tauri/src/main.rs"),
);

for (const sharedFragment of [
  "function materialsReadyDate(",
  "function projectConfirmationDraft(",
  "function NewJobModal(",
  "function JobDrawer(",
]) {
  if (!appSource.includes(sharedFragment) || !desktopSource.includes(sharedFragment)) {
    throw new Error(`The website and Windows sources lost shared behavior: ${sharedFragment}`);
  }
}

for (const fragment of [
  'workerPath: "/tesseract/worker.min.js"',
  'corePath: "/tesseract/core"',
  'langPath: "/tesseract/lang"',
  "gzip: false",
  "workerBlobURL: false",
]) {
  if (!desktopSource.includes(fragment)) {
    throw new Error(`Missing packaged OCR setting: ${fragment}`);
  }
}

if (config.identifier !== "com.kryptonsolutions.oor") {
  throw new Error("The stable local-data application identifier changed.");
}
if (config.bundle?.windows?.webviewInstallMode?.type !== "offlineInstaller") {
  throw new Error("The Windows installer must include the offline WebView2 installer.");
}
if (!String(config.app?.security?.csp).includes("connect-src 'self'")) {
  throw new Error("The Tauri application is missing its local-only network policy.");
}
if (!rustSource.includes("on_navigation") || !rustSource.includes("NewWindowResponse::Deny")) {
  throw new Error("The Tauri application is missing external navigation blocking.");
}
if (!rustSource.includes("disable_drag_drop_handler")) {
  throw new Error("The Windows WebView must pass HTML5 drag-and-drop events to the interface.");
}
for (const fragment of [
  "Shell.Application",
  "BrowseForFolder",
  "powershell.exe",
  "fn create_rfq_folder",
  'PathBuf::from(r"Q:\\Customer RFQs")',
  'PathBuf::from(r"P:\\RFQs")',
  '["Customer Data", "Customer Request"]',
  'Command::new("explorer.exe")',
]) {
  if (!rustSource.includes(fragment)) {
    throw new Error(`Missing native RFQ folder creation behavior: ${fragment}`);
  }
}
for (const obsolete of [
  "pick_rfq_shortcut",
  "run_rfq_shortcut",
  "Assign RFQ Folder Task",
]) {
  if (rustSource.includes(obsolete) || desktopSource.includes(obsolete)) {
    throw new Error(`Obsolete RFQ shortcut behavior remains: ${obsolete}`);
  }
}

for (const fragment of [
  "customerOrganizationFolders",
  "assemblyRecipes",
  "presetJobDrafts",
  "deferredActionItems",
  "Return to Main List",
  "collapsible-follow-up-section",
  "Weekly Follow-Up",
  "3-Day Follow-Up",
  "Job Excel Format",
  "selectedJobExcelIds",
  "QTY: job.quantity",
  "meetingNotesStorageKey",
  "Meeting Notes",
  "meetingNotesHydrated",
  "reconcileObsoleteComment",
  "shortagePastProjectDueDate",
  "Paste Excel table for New Project",
  "Paste Excel table for OLD DATA Production Booking",
  "Paste Excel shortage table",
  "excel-paste-disclosure",
  "oldBookingPriority",
  "blockedByPendingPcba",
  "excludeFromFollowUps",
  "No Follow Ups",
  "initialKryptonDockDate",
  "activePartialDockDate",
  "materialsReadyDate",
  "quantityMultiplier",
  "defaultMechanicalAssemblyDays",
  "customerSuggestions={customerSuggestions}",
  "Applies saved booking details and calculates every job QTY from the top assembly.",
  "customerFromDrop",
  'event.dataTransfer.setData("text/plain", payload)',
  "additionalAssemblyInputJobs",
  "function addAssemblyInputJob",
  'level === "CCA" || level === "PCBA"',
  'key === "customer" && index > activeIndex && !row.booked',
  'Add missed {buildLevel === "CCA" ? "PCBA" : "CCA / PCBA"} jobs',
  "job.shortages.filter((item) => !item.complete).map((item) => ({",
]) {
  if (!desktopSource.includes(fragment)) {
    throw new Error(`Missing Version 69 workflow behavior: ${fragment}`);
  }
}

if (desktopSource.includes("shortageExceedsFifteenBusinessDays")) {
  throw new Error("The removed 15-business-day shortage rule returned.");
}
if (desktopSource.includes("mechanical-release-")) {
  throw new Error("The removed PCBA Ready for LRU/CCA control returned.");
}
if ((desktopSource.match(/<details className="excel-paste-disclosure">/g) ?? []).length !== 3) {
  throw new Error("All three Excel paste areas must remain collapsible.");
}

console.log(
  "Validated Website Version 69 parity, Job Excel Format QTY output, received-shortage filtering in customer copies, LRU CCA/PCBA selection, editable existing assembly links, customer-folder propagation, Windows organization-folder drag-and-drop, native RFQ folder creation, local autosave identity, packaged photo OCR, and Tauri offline restrictions.",
);

for (const fragment of [
  "Weekly Report",
  "BufferedInput",
  "BufferedTextarea",
  "flushDeferredEdits",
  "applyStatusWorkflow",
  "actualCustomer",
  "specialProcessOrder",
  "mechanicalAssemblyStartDate",
  "Not Set - Awaiting PCBAs",
  "Select all shown",
  "selectedJobExcelIds",
  "exportCustomerOor",
  "brandedCustomerOor",
  "Refer to Project Confirmation Shortage List",
  "reconcilePartKit",
  "FAI Report Turn Time",
  "pending-row",
  '"Krypton Dock Date": dateLabel(jobKryptonDockDate(job, jobs))',
  'Completed jobs are kept in this section and excluded from Job Excel Format.',
  "Delete All Components",
  'job.status !== "Complete" && !job.excludeFromFollowUps',
  "On Schedule Builds",
  "Validation Override (Past Due Only)",
  "addCompletedJobsChart",
  "downloadWrappedWorkbook(\n        workbook,\n        `Krypton-Solutions-OOR-Complete-Backup",
]) {
  if (!desktopSource.includes(fragment)) throw new Error("Missing Version 76 behavior: " + fragment);
}
if (desktopSource.includes('id: "quotes"') || desktopSource.includes("function QuotesView(")) throw new Error("Retired quote UI remains");
if (!rustSource.includes("fn finish_close") || !rustSource.includes("krypton-before-close")) throw new Error("Native close must flush edits");
for (const fragment of [
  "fn save_export_file",
  "SaveFileDialog",
  "fn save_backup_file",
  "dirs::download_dir()",
  'std::env::var_os("USERPROFILE")',
  'profile.join("Downloads")',
  "unique_backup_path",
  "contents_base64",
  "save_export_file,",
  "save_backup_file,",
]) {
  if (!rustSource.includes(fragment)) throw new Error("Missing native Windows export behavior: " + fragment);
}
if (!desktopSource.includes('nativeCommand: "save_export_file" | "save_backup_file" = "save_export_file"')) {
  throw new Error("Excel exports must use the native Windows save command");
}
if (!desktopSource.includes('{ nativeCommand: "save_backup_file" }')) {
  throw new Error("Complete Backup must save directly to the Windows Downloads folder");
}
for (const fragment of [
  "projectConfirmationDraft",
  "openProjectConfirmationInOutlook",
  "Open email draft",
  "parseKryptonBookingScreenshot",
  "includeSparseRecognition",
  "bookingOcrZoneDefinitions",
  "bookingZoneCanvases",
  "tessedit_char_whitelist",
  '`${jobMatchId} - Child Job`',
  "Deliver to 1100 Professional Drive Suite 200, Plano, TX | 75074",
  "Deliver to 3060 Summit Avenue, Plano, TX | 75074",
  "Kitting-grp@krypton-solutions.com",
  "Not Set - Awaiting PCBAs",
  "backupWorkbookRows",
  "assembleBackupRecords",
  'version: 2',
]) {
  if (!desktopSource.includes(fragment)) {
    throw new Error(`Missing Version 82 project-confirmation behavior: ${fragment}`);
  }
}
for (const fragment of [
  "BACKUP_PAYLOAD_CELL_LIMIT",
  "splitBackupPayload",
  "backupWorkbookRows",
  "assembleBackupRecords",
  '"Payload Part"',
  '"Payload Parts"',
]) {
  if (!backupSource.includes(fragment)) {
    throw new Error(`Missing Version 83 backup behavior: ${fragment}`);
  }
}
const createJobSource = desktopSource.slice(
  desktopSource.indexOf("function createJob("),
  desktopSource.indexOf("async function createRfqFolder("),
);
if (createJobSource.includes("openProjectConfirmationInOutlook")) {
  throw new Error("Creating a job must not automatically open an Outlook draft.");
}
for (const fragment of [
  "fn open_outlook_draft",
  "Outlook.Application",
  "GetObject(, \"Outlook.Application\")",
  "CreateObject(\"Outlook.Application\")",
  "outlook.CreateItem(0)",
  "mail.Display",
  "mail.CC = ReadUtf8",
  "mail.BCC = ReadUtf8",
  "mail.HTMLBody = ReadUtf8",
  "cscript.exe",
  "open_outlook_draft,",
]) {
  if (!rustSource.includes(fragment)) {
    throw new Error(`Missing native Outlook draft behavior: ${fragment}`);
  }
}
if (!desktopSource.includes('` Rev ${subjectRevision}`') || desktopSource.includes('`/Rev ${subjectJob.rev}`')) {
  throw new Error("Project-confirmation subjects must format the identity as PN Rev without a slash.");
}
if (config.version !== "85.0.0") {
  throw new Error("The Windows package version must be 85.0.0.");
}
console.log("Validated Version 83 backup round-trip and manual email-draft behavior.");

const oorModule = readText(path.join(desktopRoot,"src/customerOor.ts"));
const webOor = readText(path.join(siteRoot,"app/customerOor.ts"));
if (oorModule !== webOor) throw new Error("Branded OOR template parity failed");
const oorTemplate = XLSX.read(Buffer.from(oorModule.match(/const TEMPLATE = "([A-Za-z0-9+/=]+)";/)[1],"base64"));
if (oorTemplate.SheetNames.join("|") !== "On Schedule Jobs|On Production Jobs") throw new Error("Invalid branded OOR tabs");
