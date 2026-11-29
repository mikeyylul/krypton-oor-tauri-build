import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const desktopRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const siteRoot = path.resolve(desktopRoot, "..");
const readText = (filePath) =>
  fs.readFileSync(filePath, "utf8").replace(/\r\n/g, "\n");
const appSource = readText(path.join(siteRoot, "app/page.tsx"));
const desktopSource = readText(path.join(desktopRoot, "src/App.tsx"));
const config = JSON.parse(
  fs.readFileSync(path.join(desktopRoot, "src-tauri/tauri.conf.json"), "utf8"),
);
const rustSource = readText(
  path.join(desktopRoot, "src-tauri/src/main.rs"),
);

const normalizedDesktop = desktopSource
  .replace(
    "const starterJobs: Job[] = [];\nconst exampleJobs: Job[] = [",
    "const starterJobs: Job[] = [",
  )
  .replace(
    `              window.alert(\n                "Power Automate is not opened from the offline application. Export your data here, then open Power Automate separately when you choose to use an internet-connected workflow.",\n              )`,
    `              window.open(\n                "https://make.powerautomate.com",\n                "_blank",\n                "noopener,noreferrer",\n              )`,
  )
  .replace("            Offline application", "            Open Power Automate");

if (normalizedDesktop !== appSource) {
  throw new Error(
    "The offline Tauri interface no longer matches the latest website source outside the approved offline-only changes.",
  );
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
  "Search Job Excel Format",
  'const jobExcelMatches = activeCustomerJobs.filter',
  '"Krypton Dock Date": dateLabel(jobKryptonDockDate(job))',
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
if (!desktopSource.includes('options.nativeCommand ?? "save_export_file"')) {
  throw new Error("Excel exports must use the native Windows save command");
}
if (!desktopSource.includes('{ nativeCommand: "save_backup_file" }')) {
  throw new Error("Complete Backup must save directly to the Windows Downloads folder");
}
for (const fragment of [
  "projectConfirmationDraft",
  'desktopInvoke<string>("open_outlook_draft", draft)',
  "parseKryptonBookingScreenshot",
  "includeSparseRecognition",
  '`${jobMatchId} - Child Job`',
  "Deliver to 1100 Professional Drive Suite 200, Plano, TX | 75074",
  "Deliver to 3060 Summit Avenue, Plano, TX | 75074",
  "Kitting-grp@krypton-solutions.com",
  "Not Set - Awaiting PCBAs",
]) {
  if (!desktopSource.includes(fragment)) {
    throw new Error(`Missing Version 80 project-confirmation behavior: ${fragment}`);
  }
}
for (const fragment of [
  "fn open_outlook_draft",
  "Outlook.Application",
  "$mail.Display()",
  "$mail.CC = $cc",
  "$mail.BCC = $bcc",
  "$mail.HTMLBody = $body + $signature",
  "open_outlook_draft,",
]) {
  if (!rustSource.includes(fragment)) {
    throw new Error(`Missing native Outlook draft behavior: ${fragment}`);
  }
}
if (config.version !== "80.0.0") {
  throw new Error("The Windows package version must be 80.0.0.");
}
console.log("Validated Version 80 Outlook drafts, booking-screen OCR review, and Version 79 regressions.");
