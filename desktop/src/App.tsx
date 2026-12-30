"use client";

import {
  AlertTriangle,
  Bell,
  Check,
  CheckCircle2,
  Clock3,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Download,
  Factory,
  FileText,
  FileSpreadsheet,
  Folder,
  FolderKanban,
  Gauge,
  LayoutDashboard,
  Image as ImageIcon,
  Mail,
  Menu,
  PackageCheck,
  Plus,
  Search,
  Settings2,
  StickyNote,
  Trash2,
  Upload,
  Copy,
  UserRound,
  X,
} from "lucide-react";
import * as XLSX from "xlsx";
import { brandedCustomerOor, oorExcelDate } from "./customerOor";
import {
  ComponentProps,
  useId,
  ChangeEvent,
  DragEvent,
  FormEvent,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { flushSync } from "react-dom";
import { assembleBackupRecords, backupWorkbookRows } from "./backup";


const pendingTextEdits = new Map<string, () => void>();
const pendingSaves = new Map<string, () => void>();
let textTimer: ReturnType<typeof setTimeout> | undefined;
let saveTimer: ReturnType<typeof setTimeout> | undefined;

function flushDeferredEdits() {
  clearTimeout(textTimer);
  clearTimeout(saveTimer);
  const edits = [...pendingTextEdits.values()];
  pendingTextEdits.clear();
  if (edits.length) flushSync(() => edits.forEach((edit) => edit()));
  // flushSync also commits the persistence effects before writing.
  clearTimeout(saveTimer);
  for (const [key, save] of pendingSaves) {
    try { save(); pendingSaves.delete(key); }
    catch { window.dispatchEvent(new Event("krypton-save-error")); }
  }
}
function queueTextEdit(id: string, edit: () => void) {
  pendingTextEdits.set(id, edit);
  clearTimeout(textTimer);
  textTimer = setTimeout(flushDeferredEdits, 500);
}
function useDeferredPersistence(key: string, value: unknown, hydrated: boolean) {
  useEffect(() => {
    if (!hydrated) return;
    pendingSaves.set(key, () => window.localStorage.setItem(key, JSON.stringify(value)));
    clearTimeout(saveTimer);
    saveTimer = setTimeout(flushDeferredEdits, 500);
  }, [key, value, hydrated]);
}
function BufferedInput(props: ComponentProps<"input">) {
  const id = useId();
  const latest = useRef(props);
  latest.current = props;
  const [draft, setDraft] = useState(props.value);
  useEffect(() => {
    if (!pendingTextEdits.has(id)) setDraft(props.value);
  }, [props.value, id]);
  const buffered = props.value !== undefined && !props.readOnly && Boolean(props.onChange)
    && !["checkbox", "radio", "file", "date", "time", "datetime-local", "number",
      "range", "color", "button", "submit", "hidden"].includes(props.type ?? "text");
  if (!buffered) return <input {...props} />;
  return <input {...props} value={draft ?? ""} onChange={(event) => {
    const captured = { ...event, target: event.target, currentTarget: event.currentTarget };
    setDraft(event.target.value);
    queueTextEdit(id, () => latest.current.onChange?.(captured));
  }} onBlur={(event) => {
    flushDeferredEdits();
    latest.current.onBlur?.(event);
  }} />;
}
function BufferedTextarea(props: ComponentProps<"textarea">) {
  const id = useId();
  const latest = useRef(props);
  latest.current = props;
  const [draft, setDraft] = useState(props.value);
  useEffect(() => {
    if (!pendingTextEdits.has(id)) setDraft(props.value);
  }, [props.value, id]);
  if (props.value === undefined || props.readOnly || !props.onChange) return <textarea {...props} />;
  return <textarea {...props} value={draft ?? ""} onChange={(event) => {
    const captured = { ...event, target: event.target, currentTarget: event.currentTarget };
    setDraft(event.target.value);
    queueTextEdit(id, () => latest.current.onChange?.(captured));
  }} onBlur={(event) => {
    flushDeferredEdits();
    latest.current.onBlur?.(event);
  }} />;
}

// SheetJS Community Edition ignores alignment styles on export.
// Add wrap alignment to its generated OOXML styles using its bundled ZIP writer.
function addCompletedJobsChart(
  archive: any,
  cfb: any,
  worksheetNumber: number,
) {
  const encode = (value: string) => new TextEncoder().encode(value);
  const add = (path: string, xml: string) =>
    cfb.utils.cfb_add(archive, path, encode(xml));
  const find = (suffix: string) =>
    archive.FullPaths.findIndex((path: string) => path.endsWith(suffix));
  const patchEntry = (suffix: string, update: (xml: string) => string) => {
    const index = find(suffix);
    if (index < 0) throw new Error(`Excel package entry missing: ${suffix}`);
    const entry = archive.FileIndex[index];
    const xml = update(new TextDecoder().decode(new Uint8Array(entry.content)));
    entry.content = encode(xml);
    entry.size = entry.content.length;
  };

  const sheetPath = `/xl/worksheets/sheet${worksheetNumber}.xml`;
  patchEntry(sheetPath, (xml) =>
    xml.replace(
      "</worksheet>",
      '<drawing r:id="rId999"/></worksheet>',
    ),
  );
  add(
    `xl/worksheets/_rels/sheet${worksheetNumber}.xml.rels`,
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId999" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
      "</Relationships>",
  );
  add(
    "xl/drawings/drawing1.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:twoCellAnchor><xdr:from><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>17</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Completed Jobs Delivery Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic>' +
      '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
  );
  add(
    "xl/drawings/_rels/drawing1.xml.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>' +
      "</Relationships>",
  );
  add(
    "xl/charts/chart1.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart>' +
      '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Completed Job Delivery Performance</a:t></a:r></a:p></c:rich></c:tx><c:layout/><c:overlay val="0"/></c:title>' +
      '<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="1"/>' +
      '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Jobs</c:v></c:tx>' +
      '<c:cat><c:strRef><c:f>\'Completed Jobs\'!$L$2:$L$4</c:f></c:strRef></c:cat>' +
      '<c:val><c:numRef><c:f>\'Completed Jobs\'!$M$2:$M$4</c:f></c:numRef></c:val></c:ser>' +
      '<c:axId val="97234001"/><c:axId val="97234002"/></c:barChart>' +
      '<c:catAx><c:axId val="97234001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:tickLblPos val="nextTo"/><c:crossAx val="97234002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>' +
      '<c:valAx><c:axId val="97234002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="0" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossAx val="97234001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>' +
      '</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="zero"/></c:chart></c:chartSpace>',
  );
  patchEntry("/[Content_Types].xml", (xml) =>
    xml.replace(
      "</Types>",
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
      "</Types>",
    ),
  );
}

// Excel report cells have a hard 32,767 UTF-16 character limit. The complete backup preserves the original text.
function excelReportText(value: string) {
  if (value.length <= 32767) return value;
  const suffix = "\n[Truncated for Excel; full comment retained in Krypton OOR and Complete Backup]";
  return value.slice(0, 32767 - suffix.length).replace(/[\uD800-\uDBFF]$/, "") + suffix;
}

function bytesToBase64(bytes: Uint8Array) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
  }
  return window.btoa(binary);
}

async function downloadWrappedWorkbook(
  workbook: XLSX.WorkBook,
  filename: string,
  options: {
    completedJobsChart?: boolean;
    nativeCommand?: "save_export_file" | "save_backup_file";
  } = {},
): Promise<boolean | string | null> {
  const cfb = (XLSX as any).CFB;
  const archive = cfb.read(new Uint8Array(XLSX.write(workbook, {
    type: "array", bookType: "xlsx", compression: false,
  })), { type: "buffer" });
  const index = archive.FullPaths.findIndex((path: string) => path.endsWith("/xl/styles.xml"));
  if (index < 0) throw new Error("Excel styles are missing");
  const entry = archive.FileIndex[index];
  let xml = new TextDecoder().decode(new Uint8Array(entry.content));
  xml = xml.replace(/<cellXfs([^>]*)>([\s\S]*?)<\/cellXfs>/,
    (_all, attrs, contents) => "<cellXfs" + attrs + ">" + contents.replace(
      /<xf\b([^>]*?)\/>/g,
      '<xf$1 applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>',
    ) + "</cellXfs>");
  entry.content = new TextEncoder().encode(xml);
  entry.size = entry.content.length;
  if (options.completedJobsChart) {
    const completedIndex = workbook.SheetNames.indexOf("Completed Jobs");
    if (completedIndex >= 0) addCompletedJobsChart(archive, cfb, completedIndex + 1);
  }
  const bytes = new Uint8Array(cfb.write(archive, {
    type: "buffer", fileType: "zip", compression: false,
  }));
  return saveWorkbookBytes(bytes, filename, options.nativeCommand);
}

async function saveWorkbookBytes(bytes: Uint8Array, filename: string, nativeCommand: "save_export_file" | "save_backup_file" = "save_export_file"): Promise<boolean | string | null> {
  const nativeSave = desktopInvoke<string | null>(
    nativeCommand,
    {
      defaultName: filename,
      contentsBase64: bytesToBase64(bytes),
    },
  );
  if (nativeSave) return await nativeSave;

  const url = URL.createObjectURL(new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  }));
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30_000);
  return true;
}

type Division = "Commercial" | "Aerospace";
type View =
  | "overview"
  | "commercial"
  | "aerospace"
  | "configurations"
  | "quotes"
  | "actions"
  | "follow-ups"
  | "integrations";
type ProjectType =
  | "New"
  | "Repeat"
  | "UPGRADE"
  | "Rework"
  | "RMA"
  | "Assembly Only"
  | "Board Fab Only"
  | "Layout"
  | "Part Kit";
type JobStatus =
  | "On Hold"
  | "Waiting on Parts"
  | "Waiting for PCBAs"
  | "Waiting for CCAs"
  | "Ready for Mechanical Assembly"
  | "Mechanical Assembly"
  | "Kitting"
  | "SMT"
  | "XRAY"
  | "TH ASSY"
  | "Visual QC"
  | "Testing"
  | "Rework"
  | "Shipping QC"
  | "Complete";
type PolymericsOption =
  | "Underfill"
  | "Staking"
  | "Encapsulation"
  | "Conformal Coating";

type BuildLevel = "PCBA" | "CCA" | "LRU";
type FollowUpCadence = "weekly" | "three-day";
type AssemblyRequirement = {
  id: string;
  inputLevel: Exclude<BuildLevel, "LRU">;
  ksid: string;
  pnName: string;
  pn: string;
  rev: string;
  quantityPerAssembly: number | "";
};
type AssemblyRecipe = {
  id: string;
  name: string;
  outputLevel: Exclude<BuildLevel, "PCBA">;
  outputKsid: string;
  division: Division;
  customer: string;
  pnName: string;
  outputPn: string;
  outputRev: string;
  contact: string;
  assemblyTurnDays: number;
  requirements: AssemblyRequirement[];
  createdAt: string;
};

type CustomerOrganizationFolder = {
  id: string;
  division: Division;
  name: string;
  customers: string[];
  collapsed: boolean;
};

type KsidProfile = {
  ksid: string;
  division: Division;
  customer: string;
  pnName: string;
  pn: string;
  rev: string;
  contact: string;
  lastUsed: string;
};

type DailyNote = { id: string; date: string; createdAt: string; text: string };
type RFQTag =
  | "Turnkey"
  | "Repeat"
  | "New"
  | "Assembly Only"
  | "Fabrication Only"
  | "Layout";
type QuoteUrgency = "past-due" | "due-today" | "due-tomorrow" | "scheduled";
type QuoteRecord = {
  id: string;
  division: Division;
  customer: string;
  tags: RFQTag[];
  contact: string;
  pnName: string;
  pn: string;
  quantity: string;
  rev: string;
  ksid: string;
  dueDate: string;
  createdAt: string;
  completed: boolean;
  notes: DailyNote[];
  followUpCadence?: FollowUpCadence | "";
  actionDeferralMode?: FollowUpCadence | "";
  actionDeferredUntil?: string;
};
type PartialDelivery = {
  id: string;
  quantity: string;
  dueDate: string;
  comments: string;
  completed: boolean;
};
type QuantityRelease = {
  id: string;
  quantity: number;
  date: string;
};
type MechanicalShipment = {
  id: string;
  quantity: number | "";
  mechanicalTurnDays: number;
  dockDateOverride: string;
  completed: boolean;
  workflowCompleted?: string[];
  trackingInformation: string;
};
type ShortageItem = {
  id: string;
  kspNumber: string;
  pnNumber: string;
  quantity: string;
  dueDate: string;
  customerSupplied: boolean;
  comments: string;
  complete: boolean;
};
type Job = {
  id: string;
  entryMethod?: "new-project" | "old-data";
  division: Division;
  customer: string;
  jobNumber: string;
  ksid: string;
  pnName: string;
  pn: string;
  rev: string;
  quantity: string;
  projectType: ProjectType;
  contact: string;
  dueDate: string;
  customerDueDate: string;
  poNumber: string;
  quoteNumber: string;
  status: JobStatus;
  completedDate?: string;
  buildLevel?: BuildLevel;
  familyId?: string;
  projectFamilyName?: string;
  assemblyRecipeId?: string;
  assemblyRequirements?: AssemblyRequirement[];
  linkedJobIds?: string[];
  completedQuantity?: number | null;
  quantityReleases?: QuantityRelease[];
  mechanicalShipments?: MechanicalShipment[];
  specialProcesses: string[];
  specialProcessOrder?: string[];
  mechanicalAssemblyStartDate?: string;
  mechanicalStatusManuallySet?: boolean;
  otherSpecialProcess: string;
  otherSpecialProcessTurnDays: number;
  faiReportTurnDays?: number;
  polymericsOptions: PolymericsOption[];
  createdDate: string;
  fabricationDockDate: string;
  pcbDockDate: string;
  pcbArrived: boolean;
  fabricationTurnDays: number;
  assemblyTurnDays: number;
  polymericsTurnDays: number;
  externalTestingTurnDays: number;
  allPartsReceivedDate: string;
  noShortageList: boolean;
  acceptedPartials: boolean;
  partialDeliveries: PartialDelivery[];
  smtDays: number;
  workflowCompleted: string[];
  trackingInformation?: string;
  kryptonDockDateOverride?: string;
  shortages: ShortageItem[];
  notes: DailyNote[];
  followUpCadence?: FollowUpCadence | "";
  actionDeferralMode?: FollowUpCadence | "";
  actionDeferredUntil?: string;
  excludeFromFollowUps?: boolean;
};
type ActionItem = {
  id: string;
  jobId: string;
  division: Division;
  customer: string;
  jobNumber: string;
  ksid: string;
  outstanding: string;
  dueDate: string;
};
type DockAlert = ActionItem & {
  category: "Missing PCB Dock" | "PCB Past Due";
};
type FollowUpItem = {
  job: Job;
  lastNote: DailyNote | null;
  followUpDueDate: string;
};
type WeeklyTask = {
  id: string;
  text: string;
  complete: boolean;
  createdAt: string;
};
type WeeklyWorkday = {
  date: string;
  tasks: WeeklyTask[];
};
type WeeklyWorkWeek = {
  weekStart: string;
  weekEnd: string;
  days: WeeklyWorkday[];
};
type WeeklyActionsState = {
  current: WeeklyWorkWeek;
  archives: WeeklyWorkWeek[];
};
type MeetingNote = {
  id: string;
  date: string;
  division: Division;
  customer: string;
  text: string;
  createdAt: string;
};
type MeetingCustomerOption = {
  division: Division;
  customer: string;
};

const projectTypes: ProjectType[] = [
  "New",
  "Repeat",
  "UPGRADE",
  "Rework",
  "RMA",
  "Assembly Only",
  "Board Fab Only",
  "Layout",
  "Part Kit",
];
const jobStatuses: JobStatus[] = [
  "On Hold",
  "Waiting on Parts",
  "Waiting for PCBAs",
  "Waiting for CCAs",
  "Ready for Mechanical Assembly",
  "Mechanical Assembly",
  "Kitting",
  "SMT",
  "XRAY",
  "TH ASSY",
  "Visual QC",
  "Testing",
  "Rework",
  "Shipping QC",
  "Complete",
];
const mechanicalJobStatuses: JobStatus[] = [
  "Waiting for PCBAs",
  "Waiting for CCAs",
  "Ready for Mechanical Assembly",
  "Mechanical Assembly",
  "Testing",
  "Complete",
];
const productionAgendaStatuses: JobStatus[] = [
  "Kitting",
  "SMT",
  "XRAY",
  "TH ASSY",
  "Visual QC",
  "Testing",
  "Rework",
  "Shipping QC",
];
const polymericsOptions: PolymericsOption[] = [
  "Underfill",
  "Staking",
  "Encapsulation",
  "Conformal Coating",
];
const rfqTags: RFQTag[] = [
  "Turnkey",
  "Repeat",
  "New",
  "Assembly Only",
  "Fabrication Only",
  "Layout",
];
const storageKey = "projectflow-manufacturing-v3";
const quotesStorageKey = "krypton-oor-quotes-v1";
const weeklyActionsStorageKey = "krypton-oor-weekly-actions-v1";
const meetingNotesStorageKey = "krypton-oor-meeting-notes-v1";

type DesktopBridgeWindow = Window & {
  __TAURI_INTERNALS__?: {
    invoke: <T>(
      command: string,
      args?: Record<string, unknown>,
    ) => Promise<T>;
  };
};

function desktopInvoke<T>(
  command: string,
  args?: Record<string, unknown>,
) {
  const bridge = (window as DesktopBridgeWindow).__TAURI_INTERNALS__;
  if (!bridge?.invoke) return null;
  return bridge.invoke<T>(command, args);
}

const commercialProjectCc = [
  "David.Doan@krypton-solutions.com",
  "Jovanny.Dominguez@krypton-solutions.com",
  "Sweta.Chovatiya@krypton-solutions.com",
  "chirag@krypton-solutions.com",
  "JDhugga@krypton-solutions.com",
  "KSENG@krypton-solutions.com",
  "nchheng@krypton-solutions.com",
  "fabrication@krypton-solutions.com",
];
const aerospaceProjectCc = [
  "David.Doan@krypton-solutions.com",
  "Jovanny.Dominguez@krypton-solutions.com",
  "kseng_ITAR@krypton-solutions.com",
  "chirag@krypton-solutions.com",
  "cody@krypton-solutions.com",
  "Andrew.Vavrinak@krypton-solutions.com",
  "James.Boyd@krypton-solutions.com",
  "nchheng@krypton-solutions.com",
  "ITARCam@krypton-solutions.com",
];
const projectConfirmationBcc = [
  "Kitting-grp@krypton-solutions.com",
  "purchasing@krypton-solutions.com",
];

function escapeEmailHtml(value: unknown) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function confirmationDateLabel(value: string) {
  if (!value) return "Not Set";
  const [year, month, day] = value.split("-");
  return year && month && day ? `${month}/${day}/${year}` : value;
}

function projectConfirmationTurnTimes(jobs: Job[]) {
  const family = jobs.length > 1;
  const lines: string[] = [];
  const add = (line: string) => {
    if (line && !lines.includes(line)) lines.push(line);
  };
  const suffixFor = (job: Job) =>
    family
      ? ` (${jobBuildLevel(job)} ${job.pn || job.pnName || job.jobNumber})`
      : "";

  jobs.forEach((job) => {
    const level = jobBuildLevel(job);
    const suffix = suffixFor(job);
    if (level === "PCBA" && job.fabricationTurnDays > 0) {
      add(
        `PCB Fabrication Turn Time${suffix} = ${job.fabricationTurnDays} Business Day${
          job.fabricationTurnDays === 1 ? "" : "s"
        }`,
      );
    }
    if (job.assemblyTurnDays > 0) {
      const label = level === "PCBA" ? "PCB Assembly" : `${level} Assembly`;
      add(
        `${label} Turn Time${suffix} = ${job.assemblyTurnDays} Business Day${
          job.assemblyTurnDays === 1 ? "" : "s"
        }`,
      );
    }
    orderedSpecialProcesses(job).forEach((process) => {
      const names =
        process === "Polymerics" && job.polymericsOptions.length
          ? job.polymericsOptions
          : [specialProcessLabel(job, process)];
      const days = specialProcessDays(job, process);
      names.forEach((name) =>
        add(
          days > 0
            ? `${name} Turn Time${suffix} = ${days} Business Day${days === 1 ? "" : "s"}`
            : `${name}${suffix}`,
        ),
      );
    });
  });
  return lines;
}

function projectConfirmationDraft(jobs: Job[]) {
  const rank: Record<BuildLevel, number> = { LRU: 0, CCA: 1, PCBA: 2 };
  const orderedJobs = [...jobs].sort(
    (left, right) =>
      rank[jobBuildLevel(left)] - rank[jobBuildLevel(right)],
  );
  const subjectJob = orderedJobs[0];
  const projectTypeJob =
    jobs.find((job) => job.projectType === "UPGRADE") ??
    jobs.find((job) => job.projectType === "RMA");
  const highestLevel = jobBuildLevel(subjectJob);
  const confirmationLabel =
    projectTypeJob?.projectType === "UPGRADE"
      ? "UPGRADE Project Confirmation"
      : projectTypeJob?.projectType === "RMA"
        ? "RMA Project Confirmation"
        : highestLevel === "LRU"
          ? "LRU Project Confirmation"
          : highestLevel === "CCA"
            ? "CCA Project Confirmation"
            : "Project Confirmation";
  const subjectRevision = subjectJob.rev
    .trim()
    .replace(/^rev(?:ision)?\s*/i, "");
  const projectIdentity =
    highestLevel === "PCBA"
      ? `${subjectJob.pn || subjectJob.pnName}${subjectRevision ? ` Rev ${subjectRevision}` : ""}`
      : subjectJob.pnName || subjectJob.pn;
  const subject = `${confirmationLabel} - PO ${subjectJob.poNumber} - Quote ${subjectJob.quoteNumber} - ${projectIdentity} - Job ${subjectJob.jobNumber} - KSID ${subjectJob.ksid}`;
  const division = subjectJob.division;
  const address =
    division === "Commercial"
      ? "Deliver to 1100 Professional Drive Suite 200, Plano, TX | 75074"
      : "Deliver to 3060 Summit Avenue, Plano, TX | 75074";
  const rowColors: Record<BuildLevel, string> = {
    LRU: "#e4dfec",
    CCA: "#fce4d6",
    PCBA: "#ffffff",
  };
  const tableRows = orderedJobs
    .map((job) => {
      const level = jobBuildLevel(job);
      const dockDate = jobKryptonDockDate(job, jobs);
      const dockLabel =
        dockDate
          ? confirmationDateLabel(dockDate)
          : level === "PCBA"
            ? "Not Set"
            : "Not Set - Awaiting PCBAs";
      return `<tr style="background:${rowColors[level]};">
        <td style="${emailCellStyle}">${escapeEmailHtml(job.jobNumber)}</td>
        <td style="${emailCellStyle}">${escapeEmailHtml(job.ksid)}</td>
        <td style="${emailCellStyle}">${escapeEmailHtml(job.pnName)}</td>
        <td style="${emailCellStyle}">${escapeEmailHtml(job.pn)}</td>
        <td style="${emailCellStyle}">${escapeEmailHtml(job.rev)}</td>
        <td style="${emailCellStyle}">${escapeEmailHtml(job.quantity)}</td>
        <td style="${emailCellStyle}">${level}</td>
        <td style="${emailCellStyle}">${escapeEmailHtml(dockLabel)}</td>
      </tr>`;
    })
    .join("");
  const turnTimeItems = projectConfirmationTurnTimes(orderedJobs)
    .map((line) => `<li>${escapeEmailHtml(line)}</li>`)
    .join("");
  const htmlBody = `<div style="font-family:Aptos,Calibri,Arial,sans-serif;font-size:11pt;color:#000;">
    <p>Thank you for the PO in support of Quote ${escapeEmailHtml(subjectJob.quoteNumber)}.</p>
    <p>This order has been reviewed and entered into our system; details are provided below:</p>
    <table style="border-collapse:collapse;border:1px solid #808080;" cellpadding="0" cellspacing="0">
      <thead><tr style="background:#4472c4;color:#fff;font-weight:bold;">
        ${["Job #", "KSID #", "PN Name", "PN", "Rev", "QTY", "Level/Type", "Krypton Dock Date"]
          .map((heading) => `<th style="${emailHeaderStyle}">${heading}</th>`)
          .join("")}
      </tr></thead>
      <tbody>${tableRows}</tbody>
    </table>
    <p><strong>Notes:</strong></p>
    <ul>
      <li>Scheduled ship date is tentative and subject to change based on the following:
        <ul>
          <li>Dock date for PCBs and/or parts if <strong>ordered</strong> by Krypton</li>
          <li>Dock date for PCBs and/or parts if <strong>provided</strong> to Krypton
            <ul><li><em>${escapeEmailHtml(address)}</em></li></ul>
          </li>
          <li>3rd Party testing and/or evaluation, including special processes, could affect the turn time</li>
          <li>Long lead parts and materials could affect the turn time. To assist with component sourcing and status, Krypton can provide a shortage report for review
            <ul><li>Please allow for 1-2 Business Days for Krypton to procure a Shortage List with dock dates of Materials at Risk</li></ul>
          </li>
          <li>New and/or requested EQ and ECOs, if any, could affect the turn time</li>
          <li>Turn times are based on business days (Monday - Friday) not calendar days${
            turnTimeItems ? `<ul>${turnTimeItems}</ul>` : ""
          }</li>
        </ul>
      </li>
    </ul>
    <p>Thank you again for the order and we appreciate your business. If you have any questions, please let me know.</p>
  </div>`;
  return {
    subject,
    htmlBody,
    cc: (division === "Commercial" ? commercialProjectCc : aerospaceProjectCc).join(";"),
    bcc: projectConfirmationBcc.join(";"),
  };
}

async function openProjectConfirmationInOutlook(
  jobs: Job[],
  notify: (message: string) => void,
) {
  const request = desktopInvoke<string>(
    "open_outlook_draft",
    projectConfirmationDraft(jobs),
  );
  if (!request) {
    notify(
      "Project confirmation drafts can only be opened from the installed Windows app.",
    );
    return;
  }
  try {
    await request;
    notify("Classic Outlook project confirmation draft opened.");
  } catch (error) {
    notify(
      typeof error === "string"
        ? error
        : "The job was saved, but Classic Outlook could not open the project confirmation draft.",
    );
  }
}

const emailCellStyle =
  "border:1px solid #808080;padding:6px 8px;vertical-align:top;white-space:nowrap;";
const emailHeaderStyle =
  "border:1px solid #808080;padding:6px 8px;text-align:left;white-space:nowrap;";
const assemblyRecipesStorageKey = "krypton-oor-assembly-recipes-v1";
const customerOrganizationStorageKey =
  "krypton-oor-customer-organization-folders-v1";

const chicagoDateFormatter = new Intl.DateTimeFormat("en-US", {timeZone:"America/Chicago", year:"numeric", month:"2-digit", day:"2-digit"});
function chicagoDateKey() {
  const parts = chicagoDateFormatter.formatToParts(new Date());
  const values = Object.fromEntries(
    parts.map((part) => [part.type, part.value]),
  );
  return `${values.year}-${values.month}-${values.day}`;
}

function dateKey(value: Date) {
  return value.toISOString().slice(0, 10);
}

function nextMonday(from = chicagoDateKey()) {
  const date = new Date(`${from}T12:00:00Z`);
  const days = ((8 - date.getUTCDay()) % 7) || 7;
  date.setUTCDate(date.getUTCDate() + days);
  return dateKey(date);
}

function followUpDate(mode: FollowUpCadence, from = chicagoDateKey()) {
  return mode === "weekly" ? nextMonday(from) : addCalendarDays(from, 3);
}

function nthWeekday(year: number, month: number, weekday: number, nth: number) {
  const date = new Date(Date.UTC(year, month, 1, 12));
  date.setUTCDate(1 + ((7 + weekday - date.getUTCDay()) % 7) + (nth - 1) * 7);
  return date;
}

function lastWeekday(year: number, month: number, weekday: number) {
  const date = new Date(Date.UTC(year, month + 1, 0, 12));
  date.setUTCDate(date.getUTCDate() - ((7 + date.getUTCDay() - weekday) % 7));
  return date;
}

function observedFixedHoliday(year: number, month: number, day: number) {
  const date = new Date(Date.UTC(year, month, day, 12));
  if (date.getUTCDay() === 6) date.setUTCDate(date.getUTCDate() - 1);
  if (date.getUTCDay() === 0) date.setUTCDate(date.getUTCDate() + 1);
  return date;
}

const holidayCache = new Map<number, Set<string>>();
function federalHolidays(year: number) {
  const previous = holidayCache.get(year);
  if (previous) return previous;
  const holidays = new Set([
    dateKey(observedFixedHoliday(year, 0, 1)),
    dateKey(nthWeekday(year, 0, 1, 3)),
    dateKey(nthWeekday(year, 1, 1, 3)),
    dateKey(lastWeekday(year, 4, 1)),
    dateKey(observedFixedHoliday(year, 5, 19)),
    dateKey(observedFixedHoliday(year, 6, 4)),
    dateKey(nthWeekday(year, 8, 1, 1)),
    dateKey(nthWeekday(year, 9, 1, 2)),
    dateKey(observedFixedHoliday(year, 10, 11)),
    dateKey(nthWeekday(year, 10, 4, 4)),
    dateKey(new Date(Date.UTC(year, 11, 24, 12))),
    dateKey(observedFixedHoliday(year, 11, 25)),
  ]);
  holidayCache.set(year, holidays);
  return holidays;
}

function isBusinessDay(value: Date) {
  const weekday = value.getUTCDay();
  if (weekday === 0 || weekday === 6) return false;
  const key = dateKey(value);
  const year = value.getUTCFullYear();
  return ![year - 1, year, year + 1].some((item) =>
    federalHolidays(item).has(key),
  );
}

function addBusinessDays(date: string, amount: number) {
  if (!date) return "";
  const value = new Date(`${date}T12:00:00Z`);
  let added = 0;
  while (added < Math.max(0, amount)) {
    value.setUTCDate(value.getUTCDate() + 1);
    if (isBusinessDay(value)) added += 1;
  }
  return dateKey(value);
}

function addCalendarDays(date: string, amount: number) {
  if (!date) return "";
  const value = new Date(`${date}T12:00:00Z`);
  value.setUTCDate(value.getUTCDate() + amount);
  return dateKey(value);
}

function currentWorkWeek(): WeeklyWorkWeek {
  const today = new Date(`${chicagoDateKey()}T12:00:00Z`);
  const weekday = today.getUTCDay();
  const daysFromMonday = weekday === 0 ? 6 : weekday - 1;
  today.setUTCDate(today.getUTCDate() - daysFromMonday);
  const weekStart = dateKey(today);
  const days = Array.from({ length: 5 }, (_, index) => ({
    date: addCalendarDays(weekStart, index),
    tasks: [],
  }));
  return { weekStart, weekEnd: days[4].date, days };
}

function workWeekFromStart(weekStart: string): WeeklyWorkWeek {
  const days = Array.from({ length: 5 }, (_, index) => ({
    date: addCalendarDays(weekStart, index),
    tasks: [],
  }));
  return { weekStart, weekEnd: days[4].date, days };
}

function shiftWorkWeek(weekStart: string, weeks: number) {
  return addCalendarDays(weekStart, weeks * 7);
}

function normalizeWeeklyActions(
  saved: WeeklyActionsState | null,
): WeeklyActionsState {
  const fresh = currentWorkWeek();
  if (!saved?.current?.weekStart || !Array.isArray(saved.current.days)) {
    return { current: fresh, archives: [] };
  }
  if (saved.current.weekStart === fresh.weekStart) {
    return {
      current: {
        ...saved.current,
        days: fresh.days.map((day) => ({
          date: day.date,
          tasks:
            saved.current.days.find((savedDay) => savedDay.date === day.date)
              ?.tasks ?? [],
        })),
      },
      archives: Array.isArray(saved.archives) ? saved.archives : [],
    };
  }
  const savedWeeks = Array.isArray(saved.archives) ? saved.archives : [];
  const savedCurrentWeek = savedWeeks.find(
    (week) => week.weekStart === fresh.weekStart,
  );
  const hasTasks = saved.current.days.some((day) => day.tasks?.length);
  return {
    current: savedCurrentWeek ?? fresh,
    archives: [
      ...(hasTasks ? [saved.current] : []),
      ...savedWeeks.filter(
        (week) =>
          week.weekStart !== fresh.weekStart &&
          week.weekStart !== saved.current.weekStart,
      ),
    ].slice(0, 104),
  };
}

function updateWeeklyActionsWeek(
  state: WeeklyActionsState,
  week: WeeklyWorkWeek,
) {
  if (week.weekStart === state.current.weekStart) {
    return { ...state, current: week };
  }
  const exists = state.archives.some(
    (candidate) => candidate.weekStart === week.weekStart,
  );
  return {
    ...state,
    archives: (
      exists
        ? state.archives.map((candidate) =>
            candidate.weekStart === week.weekStart ? week : candidate,
          )
        : [...state.archives, week]
    )
      .sort((a, b) => b.weekStart.localeCompare(a.weekStart))
      .slice(0, 104),
  };
}

function normalizeMeetingNotes(saved: unknown): MeetingNote[] {
  if (!Array.isArray(saved)) return [];
  return saved
    .filter((note): note is Partial<MeetingNote> => Boolean(note && typeof note === "object"))
    .map((note) => ({
      id: typeof note.id === "string" && note.id ? note.id : makeId("meeting-note"),
      date: typeof note.date === "string" ? note.date : chicagoDateKey(),
      division: note.division === "Aerospace" ? "Aerospace" : "Commercial",
      customer: typeof note.customer === "string" ? note.customer : "",
      text: typeof note.text === "string" ? note.text : "",
      createdAt:
        typeof note.createdAt === "string" ? note.createdAt : new Date().toISOString(),
    }))
    .filter((note) => note.customer && note.text);
}

function effectiveDueDate(job: Job) {
  return job.customerDueDate || job.dueDate;
}

function latestDate(dates: string[]) {
  return dates.filter(Boolean).sort().at(-1) ?? "";
}

const CUSTOMER_SUPPLIED_NOTE =
  "CUSTOMER to provide Tracking information or ETA";
const LEAD_TIME_NOTE =
  "CUSTOMER to Accept Lead Time, CFM, or Provide Alternative PN";
const OBSOLETE_ACTION_NOTE =
  "Customer needs to CFM , Provide ALT PN, or DNI";
const OBSOLETE_COMMENT = `OBSOLETE - ${OBSOLETE_ACTION_NOTE}`;

function removeAutomaticShortageNote(comments: string, note: string) {
  return comments
    .replaceAll(note, "")
    .replace(/^\s*\|\s*|\s*\|\s*$/g, "")
    .replace(/\s*\|\s*(?=\|)/g, "")
    .replace(/\n{2,}/g, "\n")
    .trim();
}

function addAutomaticShortageNote(comments: string, note: string) {
  const clean = removeAutomaticShortageNote(comments, note);
  return clean ? `${clean} | ${note}` : note;
}

function hasObsoleteComment(comments: string) {
  return /\bobsolete\b/i.test(comments);
}

function reconcileObsoleteComment(comments: string) {
  const hasObsolete = hasObsoleteComment(comments);
  const withoutAutomaticAction = comments
    .replace(
      /\s*(?:\||-)?\s*Customer needs to CFM\s*,\s*Provide ALT PN\s*,?\s*or DNI/gi,
      "",
    )
    .replace(/\s*(?:\||-)\s*$/g, "")
    .trim();
  if (!hasObsolete) return withoutAutomaticAction;
  return withoutAutomaticAction
    ? `${withoutAutomaticAction} - ${OBSOLETE_ACTION_NOTE}`
    : OBSOLETE_COMMENT;
}

function shortagePastProjectDueDate(
  item: ShortageItem,
  customerDueDate: string,
  calculatedDueDate: string,
) {
  if (
    item.complete ||
    item.customerSupplied ||
    !item.dueDate
  ) {
    return false;
  }
  return [customerDueDate, calculatedDueDate]
    .filter(Boolean)
    .some((projectDueDate) => item.dueDate > projectDueDate);
}

function applyShortageAutomation(item: ShortageItem, job: Job) {
  let comments = removeAutomaticShortageNote(
    removeAutomaticShortageNote(item.comments, CUSTOMER_SUPPLIED_NOTE),
    LEAD_TIME_NOTE,
  );
  comments = reconcileObsoleteComment(comments);
  if (hasObsoleteComment(comments)) {
    return { ...item, dueDate: item.dueDate || "", comments };
  }
  if (item.customerSupplied) {
    comments = addAutomaticShortageNote(comments, CUSTOMER_SUPPLIED_NOTE);
  } else if (
    shortagePastProjectDueDate(item, job.customerDueDate, job.dueDate)
  ) {
    comments = addAutomaticShortageNote(comments, LEAD_TIME_NOTE);
  }
  return { ...item, comments };
}

function mergeImportedShortages(
  job: Job,
  importedItems: ShortageItem[],
) {
  const imported = importedItems.map((item) =>
    applyShortageAutomation(item, job),
  );
  return [...job.shortages, ...imported];
}

function specialProcessTurnDays(job: Job) {
  return (
    (job.specialProcesses.includes("Polymerics")
      ? job.polymericsTurnDays
      : 0) +
    (job.specialProcesses.includes("External Testing")
      ? job.externalTestingTurnDays
      : 0) +
    (job.specialProcesses.includes("FAI Report") ? (job.faiReportTurnDays ?? 0) : 0) +
    (job.specialProcesses.includes("Other")
      ? job.otherSpecialProcessTurnDays
      : 0)
  );
}

function orderedSpecialProcesses(job: Job) {
  const selected = job.specialProcesses ?? [];
  const savedOrder = job.specialProcessOrder ?? [];
  return [
    ...savedOrder.filter((process) => selected.includes(process)),
    ...selected.filter((process) => !savedOrder.includes(process)),
  ];
}

function specialProcessLabel(job: Job, process: string) {
  return process === "Other"
    ? job.otherSpecialProcess.trim() || "Other Special Process"
    : process;
}

function specialProcessMilestoneKey(process: string) {
  return process === "Polymerics"
    ? "polymerics"
    : process === "External Testing"
      ? "external-testing"
      : process === "FAI Report"
        ? "fai-report"
        : "other-special-process";
}

function specialProcessDays(job: Job, process: string) {
  if (process === "Polymerics") return job.polymericsTurnDays;
  if (process === "External Testing") return job.externalTestingTurnDays;
  if (process === "FAI Report") return job.faiReportTurnDays ?? 0;
  if (process === "Other") return job.otherSpecialProcessTurnDays;
  return 0;
}

function mechanicalShipmentDates(job: Job, jobs: Job[]) {
  const inputs = linkedJobsFor(job, jobs).filter(candidate => {
    const level = jobBuildLevel(candidate);
    const usable = !isPartKit(candidate) && (level === "PCBA" || (jobBuildLevel(job) === "LRU" && level === "CCA"));
    const requirements = job.assemblyRequirements ?? [];
    return usable && (!requirements.length || requirements.some(requirement =>
      requirement.inputLevel === level && requirement.pn.trim().toLowerCase() === candidate.pn.trim().toLowerCase() &&
      (!requirement.rev || requirement.rev.trim().toLowerCase() === candidate.rev.trim().toLowerCase())));
  });
  const actualRelease = latestDate(inputs.flatMap(candidate => candidate.quantityReleases ?? []).map(release => release.date));
  const firstBase = actualRelease || job.mechanicalAssemblyStartDate || "";
  return (job.mechanicalShipments ?? []).reduce<string[]>((dates, batch, index) => {
    const base = index === 0 ? firstBase : dates[index - 1];
    dates.push(batch.dockDateOverride || addBusinessDays(base, batch.mechanicalTurnDays));
    return dates;
  }, []);
}

function mechanicalKryptonDockDate(job: Job, jobs: Job[] = []) {
  // Once shipment batches exist, their calculated/overridden dock dates are authoritative.
  if (job.mechanicalShipments?.length) {
    const dates = mechanicalShipmentDates(job, jobs);
    return dates.every(Boolean) ? latestDate(dates) : "";
  }
  if (!job.mechanicalAssemblyStartDate) return "";
  const partialDockDate = activePartialDockDate(job);
  if (partialDockDate) return partialDockDate;
  if (job.kryptonDockDateOverride) return job.kryptonDockDateOverride;
  return addBusinessDays(
    job.mechanicalAssemblyStartDate,
    job.assemblyTurnDays + specialProcessTurnDays(job),
  );
}

function jobKryptonDockDate(job: Job, jobs: Job[] = []) {
  if (isPartKit(job)) return partKitDockDate(job);
  return jobBuildLevel(job) === "PCBA"
    ? kryptonDockDate(job)
    : mechanicalKryptonDockDate(job, jobs);
}

function materialsReadyDate(job: Job) {
  return latestDate([
    job.pcbDockDate,
    job.noShortageList || job.shortages.every((item) => item.complete)
      ? job.allPartsReceivedDate : "",
    ...job.shortages.filter((item) => !item.complete && item.dueDate)
      .map((item) => item.dueDate),
  ].filter(Boolean));
}

function pcbaReadyForKitting(job: Job) {
  const partsReceived =
    job.noShortageList ||
    (job.shortages.length > 0 && job.shortages.every((item) => item.complete));
  return job.pcbArrived && partsReceived;
}

function activePartialDockDate(job: Job) {
  if (!job.acceptedPartials || !job.partialDeliveries.length) return "";
  const ordered = [...job.partialDeliveries].sort(
    (a, b) => a.dueDate.localeCompare(b.dueDate),
  );
  return (
    ordered.find((partial) => !partial.completed)?.dueDate ||
    ordered.at(-1)?.dueDate ||
    ""
  );
}

function initialKryptonDockDate(job: Job) {
  if (job.entryMethod !== "old-data" && job.dueDate) return job.dueDate;
  return job.customerDueDate || "";
}

function kryptonDockDate(job: Job) {
  if (isPartKit(job)) return partKitDockDate(job);
  const partialDockDate = activePartialDockDate(job);
  if (partialDockDate) return partialDockDate;
  if (job.kryptonDockDateOverride) return job.kryptonDockDateOverride;
  const readyDate = materialsReadyDate(job);
  if (!readyDate) return initialKryptonDockDate(job);
  return addBusinessDays(
    readyDate,
    job.assemblyTurnDays + specialProcessTurnDays(job),
  );
}

function kryptonDockDriver(job: Job) {
  const datedShortages = job.shortages.filter((item) => !item.complete && Boolean(item.dueDate));
  const longestShortageDate = latestDate(
    datedShortages.map((item) => item.dueDate),
  );
  const longestItems = datedShortages.filter(
    (item) => item.dueDate === longestShortageDate,
  );
  const itemNames = longestItems
    .map((item) => item.pnNumber || item.kspNumber)
    .filter(Boolean)
    .join(", ");

  if (!job.pcbDockDate && !longestShortageDate) {
    if (job.entryMethod !== "old-data" && job.dueDate) {
      return `Initial New Project Calculated Due Date: ${dateLabel(job.dueDate)}`;
    }
    if (job.customerDueDate) {
      return `Initial Customer Due Date: ${dateLabel(job.customerDueDate)}`;
    }
    return "Not Set — add a PCB arrival date or shortage due date";
  }
  if (!longestShortageDate || job.pcbDockDate >= longestShortageDate) {
    return `Controlled by PCB Dock Date: ${dateLabel(job.pcbDockDate)}${
      longestShortageDate
        ? ` · Longest shortage ${itemNames || "item"}: ${dateLabel(longestShortageDate)}`
        : ""
    }`;
  }
  return `Controlled by longest lead PN# ${itemNames || "not entered"}: ${dateLabel(longestShortageDate)}${
    job.pcbDockDate ? ` · PCB Dock Date: ${dateLabel(job.pcbDockDate)}` : ""
  }`;
}

function calculatedJobDueDate(job: Job, change: Partial<Job> = {}) {
  const next = { ...job, ...change };
  if (isPartKit(next)) return partKitDockDate(next);
  return addBusinessDays(
    next.createdDate,
    next.fabricationTurnDays +
      next.assemblyTurnDays +
      specialProcessTurnDays(next),
  );
}

const displayDateFormatter = new Intl.DateTimeFormat("en-US", {month:"short",day:"numeric",year:"numeric"});
function dateLabel(date: string) {
  if (!date) return "Not set";
  const parsed = new Date(`${date}T12:00:00`);
  return Number.isNaN(parsed.getTime()) ? "Not set" : displayDateFormatter.format(parsed);
}

function calendarDateParts(date: string) {
  const parsed = new Date(`${date}T12:00:00`);
  if (Number.isNaN(parsed.getTime())) return { month: "---", day: "--" };
  return {
    month: parsed.toLocaleDateString("en-US", { month: "short" }).toUpperCase(),
    day: parsed.toLocaleDateString("en-US", { day: "2-digit" }),
  };
}

function daysUntil(date: string) {
  if (!date) return 999;
  return Math.ceil(
    (new Date(`${date}T12:00:00`).getTime() -
      new Date(`${chicagoDateKey()}T12:00:00`).getTime()) /
      86_400_000,
  );
}

function dueCopy(date: string) {
  const days = daysUntil(date);
  if (!date) return "Not scheduled";
  if (days < 0) return `${Math.abs(days)}d overdue`;
  if (days === 0) return "Due today";
  return `${days}d left`;
}

function quoteUrgency(date: string): QuoteUrgency {
  const days = daysUntil(date);
  if (days < 0) return "past-due";
  if (days === 0) return "due-today";
  if (days === 1) return "due-tomorrow";
  return "scheduled";
}

function quoteUrgencyLabel(date: string) {
  const urgency = quoteUrgency(date);
  if (urgency === "past-due") return "Past due";
  if (urgency === "due-today") return "Due today";
  if (urgency === "due-tomorrow") return "Due in 1 day";
  return "Scheduled";
}

type RfqScanResult = {
  tags: RFQTag[];
  contact: string;
  pn: string;
  rev: string;
  ksid: string;
  dueDate: string;
};

function normalizeRfqShortDate(value: string) {
  const match = value.match(/(\d{1,2})[\/-](\d{1,2})(?:[\/-](\d{2,4}))?/);
  if (!match) return "";
  const year = match[3]
    ? Number(match[3]) < 100
      ? 2000 + Number(match[3])
      : Number(match[3])
    : Number(chicagoDateKey().slice(0, 4));
  return `${year}-${String(Number(match[1])).padStart(2, "0")}-${String(Number(match[2])).padStart(2, "0")}`;
}

function parseRfqScreenshot(text: string): RfqScanResult {
  const cleaned = text.replace(/[|•○◯◉◌◦☐☑☒]/g, " ").replace(/[–—]/g, "-");
  const lines = cleaned.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  const tagPatterns: Record<RFQTag, RegExp> = {
    Turnkey: /\bturn\s*-?\s*key\b/i,
    Repeat: /\brepeat\b/i,
    New: /\bnew\b/i,
    "Assembly Only": /\bassembly\s+only\b/i,
    "Fabrication Only": /\bfabrication\s+only\b/i,
    Layout: /\blayout\b/i,
  };
  const lastTagLine = lines.reduce(
    (last, line, index) => rfqTags.some((tag) => tagPatterns[tag].test(line)) ? index : last,
    -1,
  );
  // The RFQ identity is the first slash-separated text directly beneath the
  // tags. Rev can wrap onto the following OCR line, as it does on narrow cards.
  const identityStart = Math.max(0, lastTagLine + 1);
  let compositeIndex = lines.findIndex(
    (line, index) => index >= identityStart && line.includes("/") && /[A-Za-z]/.test(line),
  );
  if (compositeIndex < 0) {
    compositeIndex = lines.findIndex((line) => line.includes("/") && /[A-Za-z]/.test(line));
  }
  let composite = compositeIndex >= 0 ? lines[compositeIndex] : "";
  if (
    compositeIndex >= 0 &&
    !/\brev(?:ision)?\b/i.test(composite) &&
    /\brev(?:ision)?\b/i.test(lines[compositeIndex + 1] ?? "")
  ) {
    composite = `${composite} ${lines[compositeIndex + 1]}`;
  }
  const tagArea = compositeIndex >= 0 ? lines.slice(0, compositeIndex).join(" ") : "";
  const detectedTags = rfqTags.filter((tag) => tagPatterns[tag].test(tagArea));
  const dateMatches = [...cleaned.matchAll(/\b\d{1,2}[\/-]\d{1,2}(?:[\/-]\d{2,4})?\b/g)];
  const dueDate = normalizeRfqShortDate(dateMatches.at(-1)?.[0] ?? "");
  const parts = composite.split("/").map((part) => part.trim());
  // The control immediately before the contact is an empty checkbox. OCR may
  // render it as a circle glyph, O, 0, C, or "Co". Never import that control
  // into the contact-name field.
  const contact = (parts[0] ?? "")
    .replace(/^\s*[([{<]?\s*(?:0|o|c|co)\s*[)\]}>]?\s*[:.\-]?\s+(?=[A-Z][A-Za-z'’-]+(?:\s|$))/i, "")
    .replace(/^\s*[^A-Za-z]+/, "")
    .trim();
  const pnAndRev = parts[1] ?? "";
  const revMatch = pnAndRev.match(/\brev(?:ision)?\b\s*[:#-]?\s*([A-Za-z0-9.-]+)/i);
  const rev = revMatch?.[1] && revMatch[1] !== "-" ? revMatch[1] : "";
  const pn = pnAndRev
    .replace(/\brev(?:ision)?\b[\s\S]*$/i, "")
    .trim()
    .replace(/[-\s]+$/, "");
  const ksidSegment = (parts[2] ?? "").trim();
  const ksid = /^(?:ksid)?\s*[:#-]?\s*$/i.test(ksidSegment)
    ? ""
    : ksidSegment.replace(/^ksid\s*[:#-]?\s*/i, "").trim();
  return { tags: detectedTags, contact, pn, rev, ksid, dueDate };
}

function makeId(prefix: string) {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
}

function statusClass(status: JobStatus) {
  return status.toLowerCase().replaceAll(" ", "-");
}

function sortOperationalItems<T extends ActionItem>(items: T[]) {
  const divisionOrder: Record<Division, number> = {
    Commercial: 0,
    Aerospace: 1,
  };
  return [...items].sort(
    (a, b) =>
      divisionOrder[a.division] - divisionOrder[b.division] ||
      a.customer.localeCompare(b.customer) ||
      a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }) ||
      a.dueDate.localeCompare(b.dueDate) ||
      a.outstanding.localeCompare(b.outstanding),
  );
}

function dockAlertsForJobs(jobs: Job[]): DockAlert[] {
  const alerts: DockAlert[] = [];
  jobs
    .filter(
      (job) => job.status !== "Complete" && !isPartKit(job) && jobBuildLevel(job) === "PCBA",
    )
    .forEach((job) => {
      const fabricationDeadline = addBusinessDays(job.createdDate, 2);
      const base = {
        jobId: job.id,
        division: job.division,
        customer: job.customer,
        jobNumber: job.jobNumber,
        ksid: job.ksid,
      };
      if (!job.pcbDockDate) {
        alerts.push({
          ...base,
          id: `${job.id}-pcb-missing`,
          category: "Missing PCB Dock",
          outstanding: "PCB Dock Date not entered",
          dueDate: fabricationDeadline,
        });
      } else if (!job.pcbArrived && daysUntil(job.pcbDockDate) < 0) {
        alerts.push({
          ...base,
          id: `${job.id}-pcb-overdue`,
          category: "PCB Past Due",
          outstanding: "PCB Dock Date passed; PCB not marked arrived",
          dueDate: job.pcbDockDate,
        });
      }
    });
  return sortOperationalItems(alerts);
}

function actionItemsForJobs(jobs: Job[]): ActionItem[] {
  if (typeof window !== "undefined" && (window as any).__KRYPTON_TEST__) performance.mark("krypton-action-recalculation");
  const items: ActionItem[] = [];
  jobs
    .filter((job) => job.status !== "Complete")
    .forEach((job) => {
      const base = {
        jobId: job.id,
        division: job.division,
        customer: job.customer,
        jobNumber: job.jobNumber,
        ksid: job.ksid,
      };
      const addIfSoon = (id: string, outstanding: string, dueDate: string) => {
        if (dueDate && daysUntil(dueDate) <= 1) {
          items.push({ ...base, id: `${job.id}-${id}`, outstanding, dueDate });
        }
      };
      const buildLevel = jobBuildLevel(job);
      if (!isPartKit(job) && buildLevel === "PCBA") {
        const fabricationDeadline = addBusinessDays(job.createdDate, 2);
        if (!job.pcbDockDate) {
          addIfSoon("pcb-date", "Enter PCB Dock Date", fabricationDeadline);
        } else if (!job.pcbArrived) {
          addIfSoon("pcb-arrival", "Confirm PCB Arrived", job.pcbDockDate);
        }
      }
      if (!job.noShortageList) {
        const openShortages = job.shortages.filter((item) => !item.complete);
        if (!job.shortages.length && !job.workflowCompleted.includes("shortage-list")) {
          addIfSoon(
            "shortage-list",
            "Complete or waive Shortage List",
            addBusinessDays(job.createdDate, 2),
          );
        }
        openShortages.forEach((shortage) => {
          const partNumber = shortage.kspNumber || shortage.pnNumber || "item";
          if (shortage.customerSupplied && !shortage.dueDate) {
            items.push({
              ...base,
              id: `${job.id}-shortage-date-${shortage.id}`,
              outstanding: `Follow up for Customer Supplied Part ${partNumber} and enter a due date`,
              dueDate: "",
            });
            return;
          }
          addIfSoon(
            `shortage-${shortage.id}`,
            `Receive shortage ${partNumber}`,
            shortage.dueDate,
          );
        });
      }
      if (isPartKit(job)) return;
      if (job.acceptedPartials) {
        job.partialDeliveries
          .filter((partial) => !partial.completed)
          .forEach((partial) =>
            addIfSoon(
              `partial-${partial.id}`,
              `Accepted Partial: QTY ${partial.quantity}${partial.comments ? ` · ${partial.comments}` : ""}`,
              partial.dueDate,
            ),
          );
      }
      if (buildLevel !== "PCBA") {
        const progress = assemblyRequirementProgress(job, jobs);
        progress
          .filter((item) => !item.complete)
          .forEach((item) =>
            addIfSoon(
              `input-${item.requirement.id}`,
              `Need ${item.shortage} more ${item.requirement.inputLevel} ${item.requirement.pn}`,
              job.dueDate,
            ),
          );
        if (
          progress.length > 0 &&
          progress.every((item) => item.complete) &&
          assemblyShortagesReady(job) &&
          !job.workflowCompleted.includes("mechanical-assembly")
        ) {
          addIfSoon(
            "mechanical-assembly",
            `Complete ${buildLevel} Mechanical Assembly`,
            job.dueDate,
          );
        }
        if (
          job.workflowCompleted.includes("mechanical-assembly") &&
          !job.workflowCompleted.includes("krypton-dock")
        ) {
          addIfSoon("krypton", "Complete Krypton Dock", job.dueDate);
        }
        return;
      }
      const readyDate = materialsReadyDate(job);
      if (readyDate) {
        const kittingDue = addBusinessDays(readyDate, 1);
        if (!job.workflowCompleted.includes("kitting"))
          addIfSoon("kitting", "Complete Kitting Assembly", kittingDue);
        const smtDue = addBusinessDays(kittingDue, job.smtDays);
        if (!job.workflowCompleted.includes("smt"))
          addIfSoon("smt", "Complete SMT Process", smtDue);
        let processDue = addBusinessDays(readyDate, job.assemblyTurnDays);
        for (const process of orderedSpecialProcesses(job)) {
          processDue = addBusinessDays(processDue, specialProcessDays(job, process));
          const key = specialProcessMilestoneKey(process);
          if (!job.workflowCompleted.includes(key)) addIfSoon(key, "Complete " + specialProcessLabel(job, process), processDue);
        }
      }
      const kryptonDue = kryptonDockDate(job);
      if (!readyDate && job.specialProcesses.includes("FAI Report") && !job.workflowCompleted.includes("fai-report")) {
        addIfSoon("fai-report", "Complete FAI Report", kryptonDue || job.dueDate);
      }
      if (kryptonDue && !job.workflowCompleted.includes("krypton-dock")) {
        addIfSoon("krypton", "Complete Krypton Dock", kryptonDue);
      }
    });
  return sortOperationalItems(items);
}

function followUpItemsForJobs(jobs: Job[]): FollowUpItem[] {
  const divisionOrder: Record<Division, number> = {
    Commercial: 0,
    Aerospace: 1,
  };
  return jobs
    .filter((job) => job.status !== "Complete")
    .map((job) => {
      const lastNote =
        [...job.notes].sort((a, b) =>
          `${b.date}${b.createdAt}`.localeCompare(`${a.date}${a.createdAt}`),
        )[0] ?? null;
      return {
        job,
        lastNote,
        followUpDueDate: lastNote
          ? addCalendarDays(lastNote.date, 2)
          : job.createdDate,
      };
    })
    .filter((item) => !item.lastNote || daysUntil(item.followUpDueDate) <= 0)
    .sort(
      (a, b) =>
        divisionOrder[a.job.division] - divisionOrder[b.job.division] ||
        a.job.customer.localeCompare(b.job.customer) ||
        a.job.jobNumber.localeCompare(b.job.jobNumber, undefined, {
          numeric: true,
        }) ||
        a.followUpDueDate.localeCompare(b.followUpDueDate),
    );
}

function normalizeJob(job: Job): Job {
  return {
    ...job,
    status: normalizeMechanicalStatus(job),
    entryMethod: job.entryMethod === "old-data" ? "old-data" : "new-project",
    buildLevel: job.buildLevel ?? "PCBA",
    familyId: job.familyId ?? job.id,
    projectFamilyName: job.projectFamilyName ?? "",
    assemblyRecipeId: job.assemblyRecipeId ?? "",
    assemblyRequirements: (job.assemblyRequirements ?? []).map((item) => ({
      ...item,
      inputLevel: item.inputLevel ?? "PCBA",
      ksid: item.ksid ?? "",
      pnName: item.pnName ?? "",
      rev: item.rev ?? "",
      quantityPerAssembly:
        item.quantityPerAssembly === "" ? "" : Math.max(1, Number(item.quantityPerAssembly) || 1),
    })),
    linkedJobIds: job.linkedJobIds ?? [],
    completedQuantity:
      job.completedQuantity === null
        ? null
        : Math.min(
            quantityNumber(job.quantity),
            Math.max(0, Number(job.completedQuantity) || (job.status === "Complete" ? quantityNumber(job.quantity) : 0)),
          ),
    completedDate: job.completedDate ?? "",
    quantityReleases: (job.quantityReleases ?? []).map((release) => ({
      ...release,
      quantity: Math.max(0, Number(release.quantity) || 0),
      date: release.date || job.createdDate,
    })),
    mechanicalShipments: (job.mechanicalShipments ?? []).map((shipment) => ({
      ...shipment,
      quantity: shipment.quantity === "" ? "" : Math.max(1, Number(shipment.quantity) || 1),
      mechanicalTurnDays: Math.max(0, Number(shipment.mechanicalTurnDays) || 0),
      dockDateOverride: shipment.dockDateOverride ?? "",
      completed: shipment.completed ?? false,
      workflowCompleted: Array.isArray(shipment.workflowCompleted) ? shipment.workflowCompleted : [],
      trackingInformation: shipment.trackingInformation ?? "",
    })),
    specialProcesses: Array.isArray(job.specialProcesses)
      ? job.specialProcesses
      : [],
    specialProcessOrder: orderedSpecialProcesses({
      ...job,
      specialProcesses: Array.isArray(job.specialProcesses)
        ? job.specialProcesses
        : [],
    } as Job),
    mechanicalAssemblyStartDate: job.mechanicalAssemblyStartDate ?? "",
    otherSpecialProcess: job.otherSpecialProcess ?? "",
    otherSpecialProcessTurnDays: job.otherSpecialProcessTurnDays ?? 0,
    faiReportTurnDays: Math.max(0, Number(job.faiReportTurnDays) || 0),
    polymericsOptions: (job.polymericsOptions ?? []).map((option) =>
      option === ("Staking Encapsulation" as PolymericsOption)
        ? "Encapsulation"
        : option,
    ),
    workflowCompleted: Array.isArray(job.workflowCompleted)
      ? job.workflowCompleted
      : [],
    trackingInformation: job.trackingInformation ?? "",
    kryptonDockDateOverride: job.kryptonDockDateOverride ?? "",
    fabricationDockDate: job.fabricationDockDate ?? "",
    pcbDockDate: job.pcbDockDate ?? "",
    pcbArrived: job.pcbArrived ?? false,
    noShortageList: job.noShortageList ?? false,
    acceptedPartials: job.acceptedPartials ?? false,
    partialDeliveries: (job.partialDeliveries ?? []).map((partial) => ({
      ...partial,
      completed: partial.completed ?? false,
    })),
    pn: job.pn ?? "",
    quantity: job.quantity ?? "",
    shortages: (job.shortages ?? []).map((item) => ({
      ...item,
      quantity: item.quantity ?? "",
      comments: item.comments ?? "",
      customerSupplied: item.customerSupplied ?? false,
    })),
    notes: job.notes ?? [],
    followUpCadence:
      job.followUpCadence === "weekly" ||
      job.followUpCadence === "three-day"
        ? job.followUpCadence
        : "",
    actionDeferralMode:
      job.actionDeferralMode === "weekly" ||
      job.actionDeferralMode === "three-day"
        ? job.actionDeferralMode
        : "",
    actionDeferredUntil: job.actionDeferredUntil ?? "",
    excludeFromFollowUps: job.excludeFromFollowUps ?? false,
  };
}

function normalizeQuote(quote: QuoteRecord): QuoteRecord {
  return {
    ...quote,
    pnName: quote.pnName ?? "",
    quantity: quote.quantity ?? "",
    tags: Array.isArray(quote.tags) ? quote.tags : [],
    completed: quote.completed ?? false,
    notes: Array.isArray(quote.notes) ? quote.notes : [],
  };
}

function normalizeAssemblyRecipe(recipe: AssemblyRecipe): AssemblyRecipe {
  return {
    ...recipe,
    outputLevel: recipe.outputLevel === "LRU" ? "LRU" : "CCA",
    outputKsid: recipe.outputKsid ?? "",
    division: recipe.division === "Aerospace" ? "Aerospace" : "Commercial",
    customer: recipe.customer ?? "",
    pnName: recipe.pnName ?? recipe.name ?? "",
    outputRev: recipe.outputRev ?? "",
    contact: recipe.contact ?? "",
    assemblyTurnDays: Math.max(0, Number(recipe.assemblyTurnDays) || 0),
    requirements: (recipe.requirements ?? []).map((requirement) => ({
      ...requirement,
      inputLevel:
        recipe.outputLevel === "LRU" &&
        requirement.inputLevel === "PCBA"
          ? "PCBA"
          : recipe.outputLevel === "LRU"
            ? "CCA"
            : "PCBA",
      ksid: requirement.ksid ?? "",
      pnName: requirement.pnName ?? "",
      rev: requirement.rev ?? "",
      quantityPerAssembly: Math.max(
        1,
        Number(requirement.quantityPerAssembly) || 1,
      ),
    })),
  };
}

function normalizeKsid(value: string) {
  return cleanImportedKsid(value).toUpperCase();
}

function buildKsidProfiles(jobs: Job[], quotes: QuoteRecord[]) {
  const candidates = [
    ...jobs.map((job, index) => ({
      ksid: normalizeKsid(job.ksid),
      division: job.division,
      customer: job.customer,
      pnName: job.pnName,
      pn: job.pn,
      rev: job.rev,
      contact: job.contact,
      lastUsed: `${job.createdDate || ""}T23:59:${String(
        Math.max(0, 59 - index),
      ).padStart(2, "0")}`,
    })),
    ...quotes.map((quote) => ({
      ksid: normalizeKsid(quote.ksid),
      division: quote.division,
      customer: quote.customer,
      pnName: quote.pnName,
      pn: quote.pn,
      rev: quote.rev,
      contact: quote.contact,
      lastUsed: quote.createdAt,
    })),
  ]
    .filter((profile) => profile.ksid)
    .sort((a, b) => b.lastUsed.localeCompare(a.lastUsed));
  const profiles = new Map<string, KsidProfile>();
  for (const candidate of candidates) {
    const existing = profiles.get(candidate.ksid);
    if (!existing) {
      profiles.set(candidate.ksid, candidate);
      continue;
    }
    profiles.set(candidate.ksid, {
      ...existing,
      pnName: existing.pnName || candidate.pnName,
      pn: existing.pn || candidate.pn,
      rev: existing.rev || candidate.rev,
      contact: existing.contact || candidate.contact,
    });
  }
  return [...profiles.values()];
}

function ksidProfileFor(value: string, profiles: KsidProfile[]) {
  const normalized = normalizeKsid(value);
  return normalized
    ? profiles.find((profile) => profile.ksid === normalized) ?? null
    : null;
}

function normalizeCustomerOrganizationFolder(
  folder: CustomerOrganizationFolder,
): CustomerOrganizationFolder {
  return {
    id: folder.id || makeId("customer-organization"),
    division: folder.division === "Aerospace" ? "Aerospace" : "Commercial",
    name: folder.name?.trim() || "Organization folder",
    customers: Array.from(
      new Set((folder.customers ?? []).filter((customer) => customer.trim())),
    ),
    collapsed: folder.collapsed ?? false,
  };
}

function isPartKit(job: Pick<Job, "projectType">) {
  return job.projectType === "Part Kit";
}
function jobLevelType(job: Job) {
  return isPartKit(job) ? "Part Kit" : [job.buildLevel || "PCBA", job.projectType].filter(Boolean).join(" / ");
}
function partKitDockDate(job: Job) {
  return job.kryptonDockDateOverride || latestDate(job.shortages.filter(item => job.status === "Complete" || !item.complete).map(item => item.dueDate)) || job.customerDueDate || (job.status === "Complete" ? job.allPartsReceivedDate || job.completedDate || "" : "");
}
function reconcilePartKit(job: Job): Job {
  if (!isPartKit(job)) return job;
  const done = job.noShortageList || (job.shortages.length > 0 && job.shortages.every(item => item.complete));
  const status: JobStatus = done ? "Complete" : job.status === "On Hold" ? "On Hold" : "Waiting on Parts";
  const keys = done ? Array.from(new Set([...job.workflowCompleted, "shortage-list"])) : job.workflowCompleted.filter(key => key !== "shortage-list" && key !== "krypton-dock");
  const completedDate = done ? job.completedDate || job.allPartsReceivedDate || chicagoDateKey() : "";
  const allPartsReceivedDate = done ? job.allPartsReceivedDate || completedDate : "";
  const completedQuantity = done ? quantityNumber(job.quantity) : 0;
  if (status === job.status && completedDate === (job.completedDate || "") && allPartsReceivedDate === job.allPartsReceivedDate && completedQuantity === job.completedQuantity && keys.length === job.workflowCompleted.length) return job;
  return {...job, status, completedDate, allPartsReceivedDate, completedQuantity, workflowCompleted: keys};
}

function jobBuildLevel(job: Job): BuildLevel {
  return job.buildLevel ?? "PCBA";
}

function quantityNumber(value: string) {
  return Math.max(0, Number.parseFloat(value) || 0);
}

function linkedJobsFor(job: Job, jobs: Job[]) {
  const explicitIds = new Set(job.linkedJobIds ?? []);
  return jobs.filter(
    (candidate) =>
      candidate.id !== job.id &&
      (explicitIds.has(candidate.id) ||
        candidate.linkedJobIds?.includes(job.id) ||
        Boolean(
          job.familyId &&
            candidate.familyId &&
            job.familyId === candidate.familyId,
        )),
  );
}

function sameAssemblyInput(
  left: AssemblyRequirement,
  right: AssemblyRequirement,
) {
  return (
    left.inputLevel === right.inputLevel &&
    left.pn.trim().toLowerCase() === right.pn.trim().toLowerCase() &&
    (!left.rev ||
      !right.rev ||
      left.rev.trim().toLowerCase() === right.rev.trim().toLowerCase())
  );
}

function assemblyRequirementProgress(job: Job, jobs: Job[]) {
  const outputQuantity = Math.max(1, quantityNumber(job.quantity));
  const linkedInputs = linkedJobsFor(job, jobs);
  return (job.assemblyRequirements ?? []).map((requirement) => {
    const matchingInputs = linkedInputs
      .filter(
        (candidate) =>
          !isPartKit(candidate) && jobBuildLevel(candidate) === requirement.inputLevel &&
          candidate.pn.trim().toLowerCase() === requirement.pn.trim().toLowerCase() &&
          (!requirement.rev ||
            candidate.rev.trim().toLowerCase() === requirement.rev.trim().toLowerCase()),
      );
    const sourceIds = new Set(matchingInputs.map((candidate) => candidate.id));
    const totalAvailable = matchingInputs
      .reduce((sum, candidate) => sum + (candidate.completedQuantity ?? 0), 0);
    const required = Number(requirement.quantityPerAssembly) * outputQuantity;
    const allocatedElsewhere = jobs
      .filter(
        (candidate) =>
          candidate.id !== job.id &&
          jobBuildLevel(candidate) !== "PCBA" &&
          linkedJobsFor(candidate, jobs).some((input) => sourceIds.has(input.id)),
      )
      .reduce(
        (sum, candidate) =>
          sum +
          (candidate.assemblyRequirements ?? [])
            .filter((candidateRequirement) =>
              sameAssemblyInput(requirement, candidateRequirement),
            )
            .reduce(
              (requirementSum, candidateRequirement) =>
                requirementSum +
                Number(candidateRequirement.quantityPerAssembly || 0) *
                  Math.max(1, quantityNumber(candidate.quantity)),
              0,
            ),
        0,
      );
    const available = Math.max(0, totalAvailable - allocatedElsewhere);
    const totalDemand = required + allocatedElsewhere;
    const remainingAfterAll = totalAvailable - totalDemand;
    return {
      requirement,
      available,
      totalAvailable,
      allocatedElsewhere,
      required,
      totalDemand,
      remainingAfterAll,
      shortage: Math.max(0, required - available),
      complete: available >= required,
    };
  });
}

function buildableAssemblyQuantity(job: Job, jobs: Job[]) {
  const progress = assemblyRequirementProgress(job, jobs);
  if (!progress.length) return 0;
  return Math.max(
    0,
    Math.min(
      Math.max(0, Math.floor(quantityNumber(job.quantity))),
      Math.floor(
        Math.min(
          ...progress.map((item) =>
            Number(item.requirement.quantityPerAssembly) > 0
              ? item.available / Number(item.requirement.quantityPerAssembly)
              : 0,
          ),
        ),
      ),
    ),
  );
}

function latestLinkedReleaseDate(job: Job, jobs: Job[]) {
  return linkedJobsFor(job, jobs)
    .flatMap((candidate) => candidate.quantityReleases ?? [])
    .map((release) => release.date)
    .filter(Boolean)
    .sort()
    .at(-1) ?? job.createdDate;
}

function assemblyShortagesReady(job: Job) {
  return (
    job.noShortageList ||
    (job.shortages.length > 0 && job.shortages.every((item) => item.complete))
  );
}

function normalizeMechanicalStatus(job: Job): JobStatus {
  const level = jobBuildLevel(job);
  if ((job.status as string) === "Waiting for PCBA") return "Waiting for PCBAs";
  if (level === "PCBA" || mechanicalJobStatuses.includes(job.status)) return job.status;
  if (job.status === "Shipping QC" || job.workflowCompleted?.includes("mechanical-assembly")) return "Testing";
  if (job.mechanicalAssemblyStartDate) return "Mechanical Assembly";
  return level === "CCA" ? "Waiting for PCBAs" : "Waiting for CCAs";
}

function automaticAssemblyStatus(job: Job, jobs: Job[]): JobStatus {
  const level = jobBuildLevel(job);
  if (level === "PCBA") return job.status;
  const status = normalizeMechanicalStatus(job);
  if (status === "Complete" || status === "Mechanical Assembly" || status === "Testing" ||
      (job.mechanicalStatusManuallySet && mechanicalJobStatuses.includes(status))) return status;
  if (job.workflowCompleted.includes("mechanical-assembly")) return "Testing";
  const progress = assemblyRequirementProgress(job, jobs);
  if (progress.length > 0 && progress.every(item => item.complete) && assemblyShortagesReady(job)) {
    return "Ready for Mechanical Assembly";
  }
  if (progress.some(item => !item.complete && item.requirement.inputLevel === "PCBA")) return "Waiting for PCBAs";
  if (progress.some(item => !item.complete && item.requirement.inputLevel === "CCA")) return "Waiting for CCAs";
  return level === "CCA" ? "Waiting for PCBAs" : "Waiting for CCAs";
}

function applyStatusWorkflow(job: Job) {
  if (isPartKit(job) || jobBuildLevel(job) !== "PCBA") return job;
  const afterSmt = ["XRAY", "TH ASSY", "Visual QC", "Testing", "Rework", "Shipping QC", "Complete"];
  const completed = new Set(job.workflowCompleted);
  if (job.status === "SMT" || afterSmt.includes(job.status)) completed.add("kitting");
  if (afterSmt.includes(job.status)) completed.add("smt");
  return completed.size === job.workflowCompleted.length ? job
    : { ...job, workflowCompleted: [...completed] };
}

function reconcileAssemblyStatuses(jobs: Job[]) {
  if (typeof window !== "undefined" && (window as any).__KRYPTON_TEST__) performance.mark("krypton-graph-recalculation");
  return jobs.map((job) => {
    if (isPartKit(job)) return reconcilePartKit(job);
    const status = automaticAssemblyStatus(job, jobs);
    return applyStatusWorkflow(status === job.status ? job : { ...job, status });
  });
}

const starterJobs: Job[] = [];

const navItems: { id: View; label: string; icon: typeof LayoutDashboard }[] = [
  { id: "overview", label: "Overview", icon: LayoutDashboard },
  { id: "commercial", label: "Commercial", icon: Factory },
  { id: "aerospace", label: "Aerospace", icon: Gauge },
  { id: "actions", label: "List of Action Items", icon: AlertTriangle },
  { id: "follow-ups", label: "Follow Up List", icon: StickyNote },
  { id: "integrations", label: "Settings", icon: Settings2 },
];

export default function Home() {
  const [jobs, setJobs] = useState<Job[]>(starterJobs);
  const quotes: QuoteRecord[] = useMemo(() => [], []);
  const [activeView, setActiveView] = useState<View>("overview");
  const [selectedCustomer, setSelectedCustomer] = useState<string | null>(null);
  const [expandedDivisions, setExpandedDivisions] = useState<Division[]>([
    "Commercial",
    "Aerospace",
  ]);
  const [selectedJobId, setSelectedJobId] = useState<string | null>(null);
  const [selectedQuoteId, setSelectedQuoteId] = useState<string | null>(null);
  const [showNewJob, setShowNewJob] = useState(false);
  const [showNewRfq, setShowNewRfq] = useState(false);
  const [showOldDataImport, setShowOldDataImport] = useState(false);
  const [menuOpen, setMenuOpen] = useState(false);
  const [toast, setToast] = useState("");
  const [hydrated, setHydrated] = useState(false);
  const [weeklyActions, setWeeklyActions] = useState<WeeklyActionsState>(() => ({
    current: currentWorkWeek(),
    archives: [],
  }));
  const [weeklyActionsHydrated, setWeeklyActionsHydrated] = useState(false);
  const [meetingNotes, setMeetingNotes] = useState<MeetingNote[]>([]);
  const [meetingNotesHydrated, setMeetingNotesHydrated] = useState(false);
  const [assemblyRecipes, setAssemblyRecipes] = useState<AssemblyRecipe[]>([]);
  const [assemblyRecipesHydrated, setAssemblyRecipesHydrated] = useState(false);
  const [customerOrganizationFolders, setCustomerOrganizationFolders] =
    useState<CustomerOrganizationFolder[]>([]);
  const [customerOrganizationHydrated, setCustomerOrganizationHydrated] =
    useState(false);
  const [draggedCustomer, setDraggedCustomer] = useState<{
    division: Division;
    customer: string;
  } | null>(null);

  useEffect(() => {
    window.localStorage.removeItem(quotesStorageKey);
    const saved = window.localStorage.getItem(storageKey);
    let restored: Job[] | null = null;
    if (saved) {
      try {
        restored = JSON.parse(saved);
      } catch {
        window.localStorage.removeItem(storageKey);
      }
    }
    const frame = requestAnimationFrame(() => {
      if (restored) setJobs(reconcileAssemblyStatuses(restored.map(normalizeJob)));
      setHydrated(true);
      const params = new URLSearchParams(window.location.search);
      const jobId = params.get("job");
      if (jobId) setSelectedJobId(jobId);
      if (params.get("new") === "1") setShowNewJob(true);
    });
    return () => cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    let saved: WeeklyActionsState | null = null;
    try {
      const raw = window.localStorage.getItem(weeklyActionsStorageKey);
      if (raw) saved = JSON.parse(raw) as WeeklyActionsState;
    } catch {
      window.localStorage.removeItem(weeklyActionsStorageKey);
    }
    const frame = requestAnimationFrame(() => {
      setWeeklyActions(normalizeWeeklyActions(saved));
      setWeeklyActionsHydrated(true);
    });
    return () => cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    let saved: unknown = [];
    try {
      const raw = window.localStorage.getItem(meetingNotesStorageKey);
      if (raw) saved = JSON.parse(raw);
    } catch {
      window.localStorage.removeItem(meetingNotesStorageKey);
    }
    const frame = requestAnimationFrame(() => {
      setMeetingNotes(normalizeMeetingNotes(saved));
      setMeetingNotesHydrated(true);
    });
    return () => cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    let restored: AssemblyRecipe[] = [];
    try {
      const raw = window.localStorage.getItem(assemblyRecipesStorageKey);
      if (raw) restored = (JSON.parse(raw) as AssemblyRecipe[]).map(normalizeAssemblyRecipe);
    } catch {
      window.localStorage.removeItem(assemblyRecipesStorageKey);
    }
    const frame = requestAnimationFrame(() => {
      setAssemblyRecipes(restored);
      setAssemblyRecipesHydrated(true);
    });
    return () => cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    let restored: CustomerOrganizationFolder[] = [];
    try {
      const raw = window.localStorage.getItem(customerOrganizationStorageKey);
      if (raw) {
        restored = (JSON.parse(raw) as CustomerOrganizationFolder[]).map(
          normalizeCustomerOrganizationFolder,
        );
      }
    } catch {
      window.localStorage.removeItem(customerOrganizationStorageKey);
    }
    const frame = requestAnimationFrame(() => {
      setCustomerOrganizationFolders(restored);
      setCustomerOrganizationHydrated(true);
    });
    return () => cancelAnimationFrame(frame);
  }, []);

  useEffect(() => {
    function syncJobs(event: StorageEvent) {
      if (event.key !== storageKey || !event.newValue) return;
      try {
        const incoming = JSON.parse(event.newValue) as Job[];
        setJobs(reconcileAssemblyStatuses(incoming.map(normalizeJob)));
      } catch {
        // Ignore an incomplete write from another tab.
      }
    }
    window.addEventListener("storage", syncJobs);
    return () => window.removeEventListener("storage", syncJobs);
  }, []);

  useEffect(() => {
    function syncCustomerOrganization(event: StorageEvent) {
      if (
        event.key !== customerOrganizationStorageKey ||
        !event.newValue
      ) {
        return;
      }
      try {
        const incoming = JSON.parse(
          event.newValue,
        ) as CustomerOrganizationFolder[];
        setCustomerOrganizationFolders(
          incoming.map(normalizeCustomerOrganizationFolder),
        );
      } catch {
        // Ignore an incomplete write from another tab.
      }
    }
    window.addEventListener("storage", syncCustomerOrganization);
    return () =>
      window.removeEventListener("storage", syncCustomerOrganization);
  }, []);

  useEffect(() => {
    function syncWeeklyActions(event: StorageEvent) {
      if (event.key !== weeklyActionsStorageKey || !event.newValue) return;
      try {
        const incoming = JSON.parse(event.newValue) as WeeklyActionsState;
        setWeeklyActions(normalizeWeeklyActions(incoming));
      } catch {
        // Ignore an incomplete write from another job tab.
      }
    }
    window.addEventListener("storage", syncWeeklyActions);
    return () => window.removeEventListener("storage", syncWeeklyActions);
  }, []);

  useEffect(() => {
    function syncMeetingNotes(event: StorageEvent) {
      if (event.key !== meetingNotesStorageKey || !event.newValue) return;
      try {
        setMeetingNotes(normalizeMeetingNotes(JSON.parse(event.newValue)));
      } catch {
        // Ignore an incomplete write from another tab.
      }
    }
    window.addEventListener("storage", syncMeetingNotes);
    return () => window.removeEventListener("storage", syncMeetingNotes);
  }, []);

  useDeferredPersistence(storageKey, jobs, hydrated);
  useDeferredPersistence(weeklyActionsStorageKey, weeklyActions, weeklyActionsHydrated);
  useDeferredPersistence(meetingNotesStorageKey, meetingNotes, meetingNotesHydrated);
  useDeferredPersistence(assemblyRecipesStorageKey, assemblyRecipes, assemblyRecipesHydrated);
  useDeferredPersistence(customerOrganizationStorageKey, customerOrganizationFolders, customerOrganizationHydrated);
  useEffect(() => {
    const flush = () => flushDeferredEdits();
    const key = (event: KeyboardEvent) => { if (event.key === "Enter") flush(); };
    const close = () => { flush(); if (!pendingSaves.size) void desktopInvoke("finish_close"); };
    const error = () => notify("Your latest edits could not be saved. Free local storage and try again before closing.");
    window.addEventListener("blur", flush);
    window.addEventListener("pagehide", flush);
    window.addEventListener("beforeunload", flush);
    window.addEventListener("krypton-before-close", close);
    window.addEventListener("krypton-save-error", error);
    document.addEventListener("click", flush, true);
    document.addEventListener("submit", flush, true);
    document.addEventListener("keydown", key, true);
    return () => {
      window.removeEventListener("blur", flush);
      window.removeEventListener("pagehide", flush);
      window.removeEventListener("beforeunload", flush);
      window.removeEventListener("krypton-before-close", close);
      window.removeEventListener("krypton-save-error", error);
      document.removeEventListener("click", flush, true);
      document.removeEventListener("submit", flush, true);
      document.removeEventListener("keydown", key, true);
    };
  }, []);
  useEffect(() => {
    const timer = window.setInterval(() => {
      setWeeklyActions((state) => {
        const latestWeek = currentWorkWeek();
        return state.current.weekStart === latestWeek.weekStart
          ? state
          : normalizeWeeklyActions(state);
      });
    }, 60_000);
    return () => window.clearInterval(timer);
  }, []);
  useEffect(() => {
    if (!toast) return;
    const timer = setTimeout(() => setToast(""), 3200);
    return () => clearTimeout(timer);
  }, [toast]);

  const selectedJob = jobs.find((job) => job.id === selectedJobId) ?? null;
  const selectedQuote =
    quotes.find((quote) => quote.id === selectedQuoteId) ?? null;
  useEffect(() => {
    document.title = selectedQuote
      ? `RFQ ${selectedQuote.pn} | Krypton Solutions OOR`
      : selectedJob
      ? `Job #${selectedJob.jobNumber} Workflow | Krypton Solutions OOR`
      : showNewJob
        ? "New Project | Krypton Solutions OOR"
        : showNewRfq
          ? "New RFQ | Krypton Solutions OOR"
          : "Krypton Solutions OOR";
  }, [selectedJob, selectedQuote, showNewJob, showNewRfq]);
  const visibleJobs = useMemo(
    () =>
      jobs.filter((job) => {
        return activeView === "commercial"
          ? job.division === "Commercial"
          : activeView === "aerospace"
            ? job.division === "Aerospace"
            : true;
      }),
    [jobs, activeView],
  );

  const customerFolders = useMemo(() => {
    const division: Division =
      activeView === "aerospace" ? "Aerospace" : "Commercial";
    return Object.entries(
      jobs
        .filter((job) => job.division === division)
        .reduce<Record<string, Job[]>>((groups, job) => {
          (groups[job.customer] ??= []).push(job);
          return groups;
        }, {}),
    ).sort(([a], [b]) => a.localeCompare(b));
  }, [jobs, activeView]);
  const customersByDivision = useMemo(
    () =>
      ({
        Commercial: [...new Set(jobs.filter((job) => job.division === "Commercial").map((job) => job.customer))].sort(),
        Aerospace: [...new Set(jobs.filter((job) => job.division === "Aerospace").map((job) => job.customer))].sort(),
      }) satisfies Record<Division, string[]>,
    [jobs],
  );
  const meetingCustomerOptions = useMemo(() => {
    const options = new Map<string, MeetingCustomerOption>();
    [...jobs, ...quotes].forEach((record) => {
      const customer = record.customer.trim();
      if (!customer) return;
      options.set(`${record.division}:${customer}`, {
        division: record.division,
        customer,
      });
    });
    return [...options.values()].sort(
      (a, b) =>
        a.division.localeCompare(b.division) ||
        a.customer.localeCompare(b.customer),
    );
  }, [jobs, quotes]);
  const ksidProfiles = useMemo(
    () => buildKsidProfiles(jobs, quotes),
    [jobs, quotes],
  );
  const followUpEligibleJobs = useMemo(
    () => jobs.filter((job) => !job.excludeFromFollowUps),
    [jobs],
  );
  const allActionItems = useMemo(
    () => actionItemsForJobs(followUpEligibleJobs),
    [followUpEligibleJobs],
  );
  const actionItems = useMemo(
    () =>
      allActionItems.filter((item) => {
        const job = jobs.find((candidate) => candidate.id === item.jobId);
        return !job?.actionDeferredUntil || daysUntil(job.actionDeferredUntil) <= 0;
      }),
    [allActionItems, jobs],
  );
  const deferredActionItems = useMemo(
    () =>
      allActionItems.filter((item) => {
        const job = jobs.find((candidate) => candidate.id === item.jobId);
        return Boolean(
          job?.actionDeferredUntil && daysUntil(job.actionDeferredUntil) > 0,
        );
      }),
    [allActionItems, jobs],
  );
  const followUpItems = useMemo(
    () => followUpItemsForJobs(followUpEligibleJobs),
    [followUpEligibleJobs],
  );

  const metrics = useMemo(
    () => ({
      active: jobs.filter((job) => job.status !== "Complete").length,
      shortages: jobs
        .flatMap((job) => job.shortages)
        .filter((item) => !item.complete).length,
      late: jobs.filter(
        (job) =>
          job.status !== "Complete" && daysUntil(effectiveDueDate(job)) < 0,
      ).length,
      complete: jobs.filter((job) => job.status === "Complete").length,
    }),
    [jobs],
  );

  function notify(message: string) {
    setToast(message);
  }
  function customerFromDrop(event: DragEvent<HTMLElement>) {
    const raw =
      event.dataTransfer.getData("application/x-krypton-customer") ||
      event.dataTransfer.getData("text/plain");
    if (raw) {
      try {
        const parsed = JSON.parse(raw) as {
          division?: Division;
          customer?: string;
        };
        if (parsed.division && parsed.customer) {
          return {
            division: parsed.division,
            customer: parsed.customer,
          };
        }
      } catch {
        // Fall back to the in-app drag state below.
      }
    }
    return draggedCustomer;
  }
  function openDivision(division: Division) {
    setActiveView(division === "Commercial" ? "commercial" : "aerospace");
    setSelectedCustomer(null);
    setMenuOpen(false);
    setExpandedDivisions((current) =>
      current.includes(division) ? current : [...current, division],
    );
  }
  function toggleDivisionMenu(division: Division) {
    setExpandedDivisions((current) =>
      current.includes(division)
        ? current.filter((item) => item !== division)
        : [...current, division],
    );
  }
  function openCustomer(division: Division, customer: string) {
    setActiveView(division === "Commercial" ? "commercial" : "aerospace");
    setSelectedCustomer(customer);
    setMenuOpen(false);
  }
  function createCustomerOrganizationFolder(division: Division) {
    const name = window
      .prompt(`Enter a new ${division} organization folder name.`)
      ?.trim();
    if (!name) return;
    if (
      customerOrganizationFolders.some(
        (folder) =>
          folder.division === division &&
          folder.name.trim().toLowerCase() === name.toLowerCase(),
      )
    ) {
      notify(`A ${division} organization folder named ${name} already exists.`);
      return;
    }
    setCustomerOrganizationFolders((current) => [
      ...current,
      {
        id: makeId("customer-organization"),
        division,
        name,
        customers: [],
        collapsed: false,
      },
    ]);
    notify(`${name} organization folder created.`);
  }
  function toggleCustomerOrganizationFolder(id: string) {
    setCustomerOrganizationFolders((current) =>
      current.map((folder) =>
        folder.id === id
          ? { ...folder, collapsed: !folder.collapsed }
          : folder,
      ),
    );
  }
  function moveCustomerToOrganizationFolder(
    division: Division,
    customer: string,
    folderId: string | null,
  ) {
    setCustomerOrganizationFolders((current) =>
      current.map((folder) => {
        if (folder.division !== division) return folder;
        const withoutCustomer = folder.customers.filter(
          (item) => item.trim().toLowerCase() !== customer.trim().toLowerCase(),
        );
        return folder.id === folderId
          ? {
              ...folder,
              customers: [...withoutCustomer, customer].sort((a, b) =>
                a.localeCompare(b),
              ),
            }
          : { ...folder, customers: withoutCustomer };
      }),
    );
  }
  function deleteCustomerOrganizationFolder(id: string) {
    const folder = customerOrganizationFolders.find((item) => item.id === id);
    if (!folder) return;
    if (
      !window.confirm(
        `Delete the organization folder "${folder.name}"?\n\nIts customer groups and jobs will not be deleted. They will return to the main customer list.`,
      )
    ) {
      return;
    }
    setCustomerOrganizationFolders((current) =>
      current.filter((item) => item.id !== id),
    );
    notify(
      `${folder.name} deleted. ${folder.customers.length} customer group${
        folder.customers.length === 1 ? "" : "s"
      } preserved.`,
    );
  }
  function updateJob(id: string, change: Partial<Job>) {
    setJobs((current) => {
      const previous = current.find((job) => job.id === id);
      const datedChange: Partial<Job> = {
        ...change,
        ...(previous && jobBuildLevel(previous) !== "PCBA" && change.status && change.status !== previous.status &&
          change.mechanicalStatusManuallySet === undefined ? { mechanicalStatusManuallySet: false } : {}),
        ...(change.status === "Complete" && previous?.status !== "Complete"
          ? { completedDate: chicagoDateKey() }
          : change.status && change.status !== "Complete" && previous?.status === "Complete"
            ? { completedDate: "" }
            : {}),
      };
      const graphIndependent = Object.keys(datedChange).every((key) =>
        ["pnName", "contact", "poNumber", "quoteNumber", "notes", "trackingInformation", "dueDate", "customerDueDate", "createdDate", "pcbDockDate", "fabricationDockDate", "kryptonDockDateOverride", "allPartsReceivedDate", "fabricationTurnDays", "assemblyTurnDays", "smtDays", "faiReportTurnDays", "polymericsTurnDays", "externalTestingTurnDays", "otherSpecialProcessTurnDays", "otherSpecialProcess", "specialProcesses", "specialProcessOrder", "polymericsOptions", "mechanicalAssemblyStartDate", "partialDeliveries", "acceptedPartials"].includes(key)
        || (key === "shortages" && previous && datedChange.shortages?.length === previous.shortages.length
          && datedChange.shortages.every((item, index) => {
            const old = previous.shortages[index];
            return item.id === old.id && item.complete === old.complete;
          })));
      const next = current.map((job) => job.id === id ? { ...job, ...datedChange } : job);
      return graphIndependent
        ? next.map(job => job.id === id ? reconcilePartKit(job) : job)
        : reconcileAssemblyStatuses(next);
    });
  }
  function deferJobActions(id: string, mode: FollowUpCadence) {
    const until = followUpDate(mode);
    updateJob(id, {
      actionDeferralMode: mode,
      actionDeferredUntil: until,
    });
    notify(
      mode === "weekly"
        ? `Action items moved to Next Week Follow Ups until Monday, ${dateLabel(until)}.`
        : `Action items moved to 3-Day Follow Ups until ${dateLabel(until)}.`,
    );
  }
  function returnJobActionsToMain(id: string) {
    const job = jobs.find((item) => item.id === id);
    if (!job) return;
    const wasRecurring = Boolean(job.followUpCadence);
    updateJob(id, {
      followUpCadence: "",
      actionDeferralMode: "",
      actionDeferredUntil: "",
    });
    notify(
      wasRecurring
        ? `Job #${job.jobNumber} returned to the main Action Items list and its recurring follow-up classification was removed.`
        : `Job #${job.jobNumber} returned to the main Action Items list.`,
    );
  }
  function deleteJob(id: string) {
    const job = jobs.find((item) => item.id === id);
    if (!job) return;
    if (
      !window.confirm(
        `Delete Job #${job.jobNumber} for ${job.customer}?\n\nThis is the first confirmation. The job has not been deleted yet.`,
      )
    ) {
      return;
    }
    if (
      !window.confirm(
        `Second confirmation: permanently delete Job #${job.jobNumber}?\n\nThis removes its workflow, shortages, tracking, and attached notes from this device.`,
      )
    ) {
      notify("Job deletion canceled. No data was changed.");
      return;
    }
    setJobs((current) => {
      const next = reconcileAssemblyStatuses(
        current.filter((job) => job.id !== id),
      );
      window.localStorage.setItem(storageKey, JSON.stringify(next));
      return next;
    });
    setSelectedJobId(null);
    window.history.replaceState(null, "", window.location.pathname);
    notify("Job deleted.");
  }

  function createJob(jobOrJobs: Job | Job[]) {
    const incomingJobs = Array.isArray(jobOrJobs) ? jobOrJobs : [jobOrJobs];
    const createdIds = incomingJobs.map((createdJob) => createdJob.id);
    const createdJobs = incomingJobs.map((createdJob) =>
      normalizeJob({
        ...createdJob,
        linkedJobIds: Array.from(
          new Set([
            ...(createdJob.linkedJobIds ?? []),
            ...createdIds.filter((id) => id !== createdJob.id),
          ]),
        ),
      }),
    );
    const job = createdJobs[0];
    setJobs((current) =>
      reconcileAssemblyStatuses([...createdJobs, ...current]),
    );
    setShowNewJob(false);
    setSelectedJobId(job.id);
    window.history.replaceState(null, "", `?job=${encodeURIComponent(job.id)}`);
    setActiveView(job.division === "Commercial" ? "commercial" : "aerospace");
    notify(
      createdJobs.length === 1
        ? `Job #${job.jobNumber} created in ${job.customer}.`
        : `${createdJobs.length} linked PCBA, CCA, and LRU jobs created as one Project Family.`,
    );
  }

  async function createRfqFolder(division: Division) {
    const bridge = (window as DesktopBridgeWindow).__TAURI_INTERNALS__;
    if (!bridge?.invoke) {
      notify("RFQ folders can only be created from the installed Windows app.");
      return;
    }
    const baseFolder =
      division === "Commercial" ? "Q:\\Customer RFQs" : "P:\\RFQs";
    const folderName = window.prompt(
      `Enter the new ${division} RFQ folder name.\n\nIt will be created under:\n${baseFolder}`,
    )?.trim();
    if (!folderName) return;
    const request = desktopInvoke<string>("create_rfq_folder", {
      division,
      folderName,
    });
    if (!request) return;
    try {
      const createdPath = await request;
      notify(`${division} RFQ folder created and opened: ${createdPath}`);
    } catch (error) {
      notify(
        typeof error === "string"
          ? error
          : `The ${division} RFQ folder could not be created.`,
      );
    }
  }

  function bookOldJob(job: Job) {
    setJobs((current) => {
      const explicitLinkedIds = new Set(job.linkedJobIds ?? []);
      const familyJobs = current.filter(
        (candidate) =>
          explicitLinkedIds.has(candidate.id) ||
          Boolean(job.familyId && candidate.familyId === job.familyId),
      );
      const familyIds = familyJobs.map((candidate) => candidate.id);
      const normalized = normalizeJob({
        ...job,
        linkedJobIds: Array.from(
          new Set([...(job.linkedJobIds ?? []), ...familyIds]),
        ),
      });
      const next = current.map((candidate) =>
        familyIds.includes(candidate.id)
          ? normalizeJob({
              ...candidate,
              linkedJobIds: Array.from(
                new Set([...(candidate.linkedJobIds ?? []), normalized.id]),
              ),
            })
          : candidate,
      );
      return reconcileAssemblyStatuses([normalized, ...next]);
    });
    notify(`Job #${job.jobNumber} confirmed and booked in ${job.customer}.`);
  }

  function openJobTab(id: string) {
    setShowNewJob(false);
    setSelectedQuoteId(null);
    setSelectedJobId(id);
    window.history.replaceState(
      null,
      "",
      `${window.location.pathname}?job=${encodeURIComponent(id)}`,
    );
  }

  function openNewProjectTab() {
    setSelectedJobId(null);
    setSelectedQuoteId(null);
    setShowNewJob(true);
    window.history.replaceState(null, "", `${window.location.pathname}?new=1`);
  }

  function closeWorkspaceTab() {
    setShowNewJob(false);
    setSelectedJobId(null);
    setSelectedQuoteId(null);
    window.history.replaceState(null, "", window.location.pathname);
  }

  async function exportJobs() {
    flushDeferredEdits();
    const workbook = XLSX.utils.book_new();
    const usedSheetNames = new Set<string>();
    const safeSheetName = (requested: string) => {
      const base = requested.replace(/[\\/?*\[\]:]/g, " ").replace(/\s+/g, " ").trim() || "Jobs";
      let name = base.slice(0, 31);
      let suffix = 2;
      while (usedSheetNames.has(name.toLowerCase())) {
        const ending = ` ${suffix++}`;
        name = `${base.slice(0, 31 - ending.length)}${ending}`;
      }
      usedSheetNames.add(name.toLowerCase());
      return name;
    };
    const excelDate = (value: string) =>
      value ? new Date(`${value}T12:00:00`) : "";
    const latestNote = (job: Job) =>
      [...job.notes].sort((a, b) =>
        `${b.date}${b.createdAt}`.localeCompare(`${a.date}${a.createdAt}`),
      )[0];
    const specialNotes = (job: Job) => {
      const notes: string[] = [];
      const processes = orderedSpecialProcesses(job).map((process) =>
        specialProcessLabel(job, process),
      );
      if (processes.length) notes.push(`Special processes: ${processes.join(", ")}`);
      if (!job.noShortageList && !job.shortages.length && !job.workflowCompleted.includes("shortage-list")) {
        notes.push("Shortage list has not been pulled");
      }
      const pending = job.shortages.filter((item) => !item.complete);
      const undated = pending.filter((item) => !item.dueDate);
      if (undated.length) {
        notes.push(`Missing shortage dates: ${undated.map((item) => item.pnNumber || item.kspNumber || "Unnamed item").join(", ")}`);
      }
      const longestDate = latestDate(pending.map((item) => item.dueDate));
      if (longestDate) {
        const items = pending
          .filter((item) => item.dueDate === longestDate)
          .map((item) => item.pnNumber || item.kspNumber || "Unnamed item");
        notes.push(`Longest shortage lead: ${items.join(", ")} due ${shortageReportDate(longestDate)}`);
      }
      if (!isPartKit(job) && jobBuildLevel(job) === "PCBA") {
        if (!job.pcbDockDate) notes.push("PCB Dock Date is not set");
        else if (!job.workflowCompleted.includes("fabrication-dock")) {
          notes.push("PCB Dock Date has not been confirmed");
        }
      }
      return notes.join("\n");
    };
    const groups = new Map<string, { label: string; jobs: Job[] }>();
    jobs.filter((job) => job.status !== "Complete").forEach((job) => {
      const folder = customerOrganizationFolders.find(
        (item) =>
          item.division === job.division &&
          item.customers.some(
            (customer) => customer.trim().toLowerCase() === job.customer.trim().toLowerCase(),
          ),
      );
      const key = folder ? `folder:${folder.id}` : `customer:${job.division}:${job.customer.trim().toLowerCase()}`;
      const group = groups.get(key) ?? { label: folder?.name ?? job.customer, jobs: [] };
      group.jobs.push(job);
      groups.set(key, group);
    });
    [...groups.values()]
      .sort((a, b) => a.label.localeCompare(b.label))
      .forEach((group) => {
        const rows = group.jobs
          .sort((a, b) => a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }))
          .map((job) => ({
            "Customer Name": job.customer,
            "Job#": job.jobNumber,
            KSID: job.ksid,
            "PN Name": job.pnName,
            "PN and Rev": [job.pn, job.rev ? `Rev ${job.rev}` : ""].filter(Boolean).join(" "),
            "Project Created": excelDate(job.createdDate),
            "PO#": job.poNumber,
            "Quote#": job.quoteNumber,
            "Current Status of Job": job.status,
            "Latest Note": excelReportText(latestNote(job)?.text ?? ""),
            "Krypton Dock Date": excelDate(jobKryptonDockDate(job, jobs)),
            "Special Notes": excelReportText(specialNotes(job)),
          }));
        const sheet = XLSX.utils.json_to_sheet(rows, {
          header: [
            "Customer Name", "Job#", "KSID", "PN Name", "PN and Rev",
            "Project Created", "PO#", "Quote#", "Current Status of Job",
            "Latest Note", "Krypton Dock Date", "Special Notes",
          ],
          cellDates: true,
        });
        sheet["!cols"] = [
          { wch: 24 }, { wch: 14 }, { wch: 16 }, { wch: 28 }, { wch: 26 },
          { wch: 16 }, { wch: 18 }, { wch: 18 }, { wch: 24 }, { wch: 48 },
          { wch: 18 }, { wch: 58 },
        ];
        sheet["!autofilter"] = { ref: sheet["!ref"]! };
        XLSX.utils.book_append_sheet(workbook, sheet, safeSheetName(group.label));
      });

    const completedJobs = jobs
      .filter((job) => job.status === "Complete")
      .sort((a, b) => a.customer.localeCompare(b.customer) || a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }));
    const completedRows = completedJobs.map((job) => {
      const note = latestNote(job);
      const dockDate = jobKryptonDockDate(job, jobs);
      const completionDate = job.completedDate || note?.date || chicagoDateKey();
      const deliveryResult = !dockDate
        ? "Not Set"
        : completionDate < dockDate
          ? "Early"
          : completionDate === dockDate
            ? "On Time"
            : "Past Due";
      return [
        job.customer,
        job.jobNumber,
        job.ksid,
        job.pnName,
        [job.pn, job.rev ? `Rev ${job.rev}` : ""].filter(Boolean).join(" "),
        excelDate(job.createdDate),
        excelDate(dockDate),
        deliveryResult,
        "",
        excelDate(completionDate),
      ];
    });
    const completedSheet = XLSX.utils.aoa_to_sheet([
      [
        "Customer Name", "Job #", "KSID", "PN Name", "PN and Rev",
        "Project Created", "Krypton Due Date", "Delivered On Time?",
        "Validation Override (Past Due Only)", "Completion Date (calculation)",
        "", "Delivery Result", "Count",
      ],
      ...completedRows,
    ], { cellDates: true });
    const completedLastRow = Math.max(2, completedRows.length + 1);
    for (let row = 2; row <= completedRows.length + 1; row += 1) {
      completedSheet[`H${row}`] = {
        t: "s",
        v: completedRows[row - 2][7],
        f: `IF(G${row}="","Not Set",IF(I${row}="Job was completed on time","On Time",IF(J${row}<G${row},"Early",IF(J${row}=G${row},"On Time","Past Due"))))`,
      } as any;
    }
    completedSheet.L1 = { t: "s", v: "Delivery Result" };
    completedSheet.M1 = { t: "s", v: "Count" };
    ["Early", "On Time", "Past Due"].forEach((label, index) => {
      const row = index + 2;
      completedSheet[`L${row}`] = { t: "s", v: label };
      completedSheet[`M${row}`] = {
        t: "n",
        v: completedRows.filter((item) => item[7] === label).length,
        f: `COUNTIF(H2:H${completedLastRow},"${label}")`,
      } as any;
    });
    completedSheet["!ref"] = `A1:M${Math.max(completedRows.length + 1, 4)}`;
    completedSheet["!cols"] = [
      { wch: 24 }, { wch: 14 }, { wch: 16 }, { wch: 28 }, { wch: 26 },
      { wch: 16 }, { wch: 18 }, { wch: 19 }, { wch: 36 }, { wch: 14, hidden: true },
      { wch: 3 }, { wch: 18 }, { wch: 10 },
    ];
    completedSheet["!autofilter"] = { ref: `A1:I${completedLastRow}` };
    XLSX.utils.book_append_sheet(workbook, completedSheet, safeSheetName("Completed Jobs"));
    (workbook as any).Workbook = {
      ...((workbook as any).Workbook ?? {}),
      CalcPr: { calcMode: "auto", fullCalcOnLoad: "1", forceFullCalc: "1" },
    };

    try {
      const saved = await downloadWrappedWorkbook(
        workbook,
        `Krypton-Solutions-OOR-Jobs-${chicagoDateKey()}.xlsx`,
        { completedJobsChart: true },
      );
      notify(saved ? "Excel workbook saved." : "Excel export canceled.");
    } catch {
      notify("The Excel workbook could not be saved. Please try again.");
    }
  }

  async function exportCompleteBackup() {
    flushDeferredEdits();
    const workbook = XLSX.utils.book_new();
    const backupRows = [
      ...backupWorkbookRows(
        "Backup Info",
        "Krypton Solutions OOR",
        {
          format: "krypton-solutions-oor-backup",
          version: 2,
          exportedAt: new Date().toISOString(),
        },
      ),
      ...jobs.flatMap((job) => backupWorkbookRows("Job", job.id, job)),
      ...assemblyRecipes.flatMap((recipe) =>
        backupWorkbookRows("Assembly Recipe", recipe.id, recipe),
      ),
      ...customerOrganizationFolders.flatMap((folder) =>
        backupWorkbookRows("Customer Organization Folder", folder.id, folder),
      ),
      ...backupWorkbookRows(
        "Weekly Actions",
        weeklyActions.current.weekStart,
        weeklyActions,
      ),
      ...backupWorkbookRows(
        "Meeting Notes",
        "All Meeting Notes",
        meetingNotes,
      ),
    ];
    const backupSheet = XLSX.utils.json_to_sheet(backupRows);
    backupSheet["!cols"] = [
      { wch: 30 },
      { wch: 28 },
      { wch: 12 },
      { wch: 12 },
      { wch: 100 },
    ];
    XLSX.utils.book_append_sheet(workbook, backupSheet, "Complete Backup");

    const summarySheet = XLSX.utils.aoa_to_sheet([
      ["Krypton Solutions OOR Complete Backup"],
      ["Exported", new Date().toLocaleString()],
      ["Jobs", jobs.length],
      ["Assembly Configurations", assemblyRecipes.length],
      ["Customer Organization Folders", customerOrganizationFolders.length],
      ["Weekly Action Archives", weeklyActions.archives.length],
      ["Meeting Notes", meetingNotes.length],
      ["Backup Format", "Version 2 - oversized records are split safely across rows"],
      [],
      [
        "Important",
        "Use Settings > Import Complete Backup to restore this file. Do not edit the Complete Backup sheet.",
      ],
    ]);
    summarySheet["!cols"] = [{ wch: 28 }, { wch: 100 }];
    XLSX.utils.book_append_sheet(workbook, summarySheet, "Read Me");
    try {
      const saved = await downloadWrappedWorkbook(
        workbook,
        `Krypton-Solutions-OOR-Complete-Backup-${chicagoDateKey()}.xlsx`,
        { nativeCommand: "save_backup_file" },
      );
      if (typeof saved === "string") {
        notify(`Complete backup saved to ${saved}`);
      } else {
        notify(saved ? "Complete Excel backup downloaded." : "Backup export canceled.");
      }
    } catch (error) {
      const details = typeof error === "string"
        ? error
        : error instanceof Error
          ? error.message
          : "Unknown Windows save error.";
      notify(`The complete backup could not be saved: ${details}`);
    }
  }

  async function importCompleteBackup(event: ChangeEvent<HTMLInputElement>) {
    const input = event.currentTarget;
    const file = input.files?.[0];
    if (!file) return;
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: "array" });
      const sheet = workbook.Sheets["Complete Backup"];
      if (!sheet) throw new Error("Missing backup sheet");
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
        defval: "",
      });
      const parsed = assembleBackupRecords(rows);
      const infoRow = parsed.find((row) => row.type === "Backup Info");
      const info = infoRow ? JSON.parse(infoRow.payload) : null;
      if (info?.format !== "krypton-solutions-oor-backup") {
        throw new Error("Invalid backup format");
      }
      const importedJobs = parsed
        .filter((row) => row.type === "Job")
        .map((row) => normalizeJob(JSON.parse(row.payload) as Job));
      const importedRecipes = parsed
        .filter((row) => row.type === "Assembly Recipe")
        .map((row) =>
          normalizeAssemblyRecipe(JSON.parse(row.payload) as AssemblyRecipe),
        );
      const importedOrganizationFolders = parsed
        .filter((row) => row.type === "Customer Organization Folder")
        .map((row) =>
          normalizeCustomerOrganizationFolder(
            JSON.parse(row.payload) as CustomerOrganizationFolder,
          ),
        );
      const weeklyRow = parsed.find((row) => row.type === "Weekly Actions");
      const importedWeekly = weeklyRow
        ? normalizeWeeklyActions(JSON.parse(weeklyRow.payload) as WeeklyActionsState)
        : normalizeWeeklyActions(null);
      const meetingNotesRow = parsed.find((row) => row.type === "Meeting Notes");
      const importedMeetingNotes = meetingNotesRow
        ? normalizeMeetingNotes(JSON.parse(meetingNotesRow.payload))
        : [];
      const approved = window.confirm(
        `Import ${importedJobs.length} jobs, ${importedRecipes.length} assembly configurations, ${importedOrganizationFolders.length} organization folders, and ${importedMeetingNotes.length} meeting notes from ${file.name}?\n\nThis will replace the jobs, configurations, organization folders, Weekly Actions, and Meeting Notes currently stored on this computer.`,
      );
      if (!approved) {
        notify("Backup import canceled. No data was changed.");
        return;
      }
      setJobs(reconcileAssemblyStatuses(importedJobs));
      setAssemblyRecipes(importedRecipes);
      setCustomerOrganizationFolders(importedOrganizationFolders);
      setWeeklyActions(importedWeekly);
      setMeetingNotes(importedMeetingNotes);
      setSelectedJobId(null);
      setSelectedQuoteId(null);
      setShowNewJob(false);
      notify(
        `Backup restored: ${importedJobs.length} jobs, ${importedRecipes.length} assembly configurations, ${importedOrganizationFolders.length} organization folders, and ${importedMeetingNotes.length} meeting notes.`,
      );
    } catch {
      notify("This file is not a valid Krypton Solutions OOR complete backup.");
    } finally {
      input.value = "";
    }
  }

  const title =
    activeView === "overview"
      ? "Production overview"
      : activeView === "configurations"
        ? "Preset Mechanical Configs"
      : (navItems.find((item) => item.id === activeView)?.label ??
        "Krypton Solutions OOR");

  return (
    <div className="app-shell manufacturing-app">
      <aside className={`sidebar ${menuOpen ? "open" : ""}`}>
        <div className="brand">
          <span className="brand-mark">
            <i />
            <i />
            <i />
          </span>
          <span className="brand-name">
            Krypton Solutions <span>OOR</span>
          </span>
        </div>
        <div className="workspace-label">MANUFACTURING CONTROL</div>
        <nav aria-label="Main navigation">
          {navItems.map((item) => {
            const Icon = item.icon;
            const division =
              item.id === "commercial"
                ? "Commercial"
                : item.id === "aerospace"
                  ? "Aerospace"
                  : null;
            if (division) {
              const isExpanded = expandedDivisions.includes(division);
              const organizationFolders = customerOrganizationFolders
                .filter((folder) => folder.division === division)
                .sort((a, b) => a.name.localeCompare(b.name));
              const availableCustomers = new Set(
                customersByDivision[division],
              );
              const actualCustomer = (name: string) =>
                customersByDivision[division].find((customer) => customer === name)
                ?? customersByDivision[division].find((customer) =>
                  customer.trim().toLowerCase() === name.trim().toLowerCase()) ?? name;
              const assignedCustomers = new Set(
                organizationFolders.flatMap((folder) =>
                  folder.customers.map(actualCustomer).filter((customer) =>
                    availableCustomers.has(customer),
                  ),
                ),
              );
              const unfiledCustomers = customersByDivision[division].filter(
                (customer) => !assignedCustomers.has(customer),
              );
              const customerButton = (customer: string) => (
                <button
                  className={
                    activeView === item.id && selectedCustomer === customer
                      ? "active"
                      : ""
                  }
                  draggable
                  key={customer}
                  onDragStart={(event) => {
                    const payload = JSON.stringify({ division, customer });
                    setDraggedCustomer({ division, customer });
                    event.dataTransfer.setData("text/plain", payload);
                    try {
                      event.dataTransfer.setData(
                        "application/x-krypton-customer",
                        payload,
                      );
                    } catch {
                      // WebView2 always keeps the text/plain and state fallbacks.
                    }
                    event.dataTransfer.effectAllowed = "move";
                  }}
                  onDragEnd={() => setDraggedCustomer(null)}
                  onClick={() => openCustomer(division, customer)}
                >
                  <span className="subnav-branch" />
                  <span>{customer}</span>
                  <b>
                    {
                      jobs.filter(
                        (job) =>
                          job.division === division &&
                          job.customer === customer &&
                          job.status !== "Complete",
                      ).length
                    }
                  </b>
                </button>
              );
              return (
                <div className="division-nav-group" key={item.id}>
                  <div className="division-nav-row">
                    <button
                      className={
                        activeView === item.id && !selectedCustomer ? "active" : ""
                      }
                      onClick={() => openDivision(division)}
                    >
                      <Icon size={19} />
                      <span>{item.label}</span>
                      <b>{jobs.filter((job) => job.division === division && job.status !== "Complete").length}</b>
                    </button>
                    <button
                      className="division-expand-button"
                      aria-label={`${isExpanded ? "Collapse" : "Expand"} ${division} customer sub-categories`}
                      aria-expanded={isExpanded}
                      onClick={() => toggleDivisionMenu(division)}
                    >
                      {isExpanded ? <ChevronUp size={16} /> : <ChevronDown size={16} />}
                    </button>
                  </div>
                  {isExpanded && (
                    <div className="customer-subnav">
                      <button
                        className="organization-folder-create"
                        onClick={() =>
                          createCustomerOrganizationFolder(division)
                        }
                      >
                        <Plus size={14} />
                        <span>New organization folder</span>
                      </button>
                      {organizationFolders.map((folder) => {
                        const folderCustomers = folder.customers.map(actualCustomer).filter(
                          (customer) => availableCustomers.has(customer),
                        );
                        return (
                          <section
                            className="organization-folder"
                            key={folder.id}
                            onDragOver={(event) => {
                              event.preventDefault();
                              event.dataTransfer.dropEffect = "move";
                            }}
                            onDrop={(event) => {
                              event.preventDefault();
                              event.stopPropagation();
                              const dragged = customerFromDrop(event);
                              if (dragged?.division === division) {
                                moveCustomerToOrganizationFolder(
                                  division,
                                  dragged.customer,
                                  folder.id,
                                );
                                notify(
                                  `${dragged.customer} moved into ${folder.name}.`,
                                );
                              }
                              setDraggedCustomer(null);
                            }}
                          >
                            <div className="organization-folder-heading">
                              <button
                                className="organization-folder-toggle"
                                aria-expanded={!folder.collapsed}
                                aria-label={`${
                                  folder.collapsed ? "Expand" : "Collapse"
                                } ${folder.name}`}
                                onClick={() =>
                                  toggleCustomerOrganizationFolder(folder.id)
                                }
                              >
                                {folder.collapsed ? (
                                  <ChevronRight size={15} />
                                ) : (
                                  <ChevronDown size={15} />
                                )}
                                <Folder size={14} />
                                <span>{folder.name}</span>
                                <b>{folderCustomers.length}</b>
                              </button>
                              <button
                                className="organization-folder-delete"
                                aria-label={`Delete ${folder.name} organization folder`}
                                title="Delete folder; preserve customer groups"
                                onClick={() =>
                                  deleteCustomerOrganizationFolder(folder.id)
                                }
                              >
                                <Trash2 size={13} />
                              </button>
                            </div>
                            {!folder.collapsed && (
                              <div className="organization-folder-customers">
                                {folderCustomers.map(customerButton)}
                                {!folderCustomers.length && (
                                  <small>Drag a customer group here</small>
                                )}
                              </div>
                            )}
                          </section>
                        );
                      })}
                      {unfiledCustomers.length > 0 && (
                        <div
                          className="organization-folder-customers unfiled-customer-list"
                          onDragOver={(event) => event.preventDefault()}
                          onDrop={(event) => {
                            event.preventDefault();
                              event.stopPropagation();
                            const dragged = customerFromDrop(event);
                            if (dragged?.division === division) {
                              moveCustomerToOrganizationFolder(
                                division,
                                dragged.customer,
                                null,
                              );
                            }
                            setDraggedCustomer(null);
                          }}
                        >
                          {unfiledCustomers.map(customerButton)}
                        </div>
                      )}
                      {!customersByDivision[division].length && (
                        <small>No customer sub-categories yet</small>
                      )}
                    </div>
                  )}
                </div>
              );
            }
            return (
              <button
                key={item.id}
                className={activeView === item.id ? "active" : ""}
                onClick={() => {
                  setActiveView(item.id);
                  setMenuOpen(false);
                }}
              >
                <Icon size={19} />
                <span>{item.label}</span>
                {item.id === "actions" && actionItems.length > 0 && (
                  <b>{actionItems.length}</b>
                )}
                {item.id === "follow-ups" && followUpItems.length > 0 && (
                  <b>{followUpItems.length}</b>
                )}
              </button>
            );
          })}
        </nav>
        <div className="sidebar-bottom">
          <button
            className="microsoft-card"
            onClick={() => setActiveView("integrations")}
          >
            <span className="connection-label">
              <Settings2 size={16} /> Settings
            </span>
            <small>Backups, imports, and RFQ folder tasks</small>
          </button>
          <div className="profile-card">
            <span className="avatar">MN</span>
            <span>
              <strong>Michael Nguyen</strong>
              <small>Production workspace</small>
            </span>
          </div>
        </div>
      </aside>
      {menuOpen && (
        <button
          className="mobile-scrim"
          aria-label="Close navigation"
          onClick={() => setMenuOpen(false)}
        />
      )}

      <main className="main-content">
        <header className="topbar">
          <button
            className="menu-button"
            aria-label="Open navigation"
            onClick={() => setMenuOpen(true)}
          >
            <Menu />
          </button>
          <div>
            <p className="eyebrow">Krypton Solutions OOR</p>
            <h1>{title}</h1>
            <p className="date-line">Version 85.1 · {dateLabel(chicagoDateKey())}</p>
          </div>
          <div className="topbar-actions">
            {(activeView === "commercial" || activeView === "aerospace") && (
              <button className="button primary" onClick={openNewProjectTab}>
                <Plus size={18} /> New project
              </button>
            )}
            <button
              className="button secondary excel-button"
              onClick={exportJobs}
            >
              <Download size={17} /> Export Excel
            </button>
            <button className="icon-button">
              <Bell size={20} />
            </button>
            <button className="icon-button">
              <UserRound size={21} />
            </button>
          </div>
        </header>

        {activeView === "overview" && (
          <Overview
            jobs={jobs}
            metrics={metrics}
            onOpen={openJobTab}
            onView={setActiveView}
            onWeeklyReport={() => downloadWeeklyReport(jobs)}
          />
        )}
        {(activeView === "commercial" || activeView === "aerospace") && (
          <DivisionView
            division={activeView === "commercial" ? "Commercial" : "Aerospace"}
            folders={customerFolders}
            jobs={visibleJobs}
            customer={selectedCustomer}
            onCustomerChange={setSelectedCustomer}
            onOpen={openJobTab}
            onNew={openNewProjectTab}
            onUpdateJob={updateJob}
            notify={notify}
          />
        )}
        {activeView === "configurations" && (
          <AssemblyConfigurationsView
            recipes={assemblyRecipes}
            onChange={setAssemblyRecipes}
            ksidProfiles={ksidProfiles}
            customersByDivision={customersByDivision}
            onBack={() => setActiveView("integrations")}
            notify={notify}
          />
        )}
        {activeView === "actions" && (
          <ActionItemsView
            items={actionItems}
            deferredItems={deferredActionItems}
            jobs={jobs}
            onOpen={openJobTab}
            onDefer={deferJobActions}
            onReturnToMain={returnJobActionsToMain}
          />
        )}
        {activeView === "follow-ups" && (
          <FollowUpListView
            items={followUpItems}
            onOpen={openJobTab}
            onUpdate={updateJob}
            notify={notify}
          />
        )}
        {activeView === "integrations" && (
          <IntegrationsView
            onExport={exportJobs}
            onExportBackup={exportCompleteBackup}
            onImportBackup={importCompleteBackup}
            onOpenOldData={() => setShowOldDataImport(true)}
            onOpenConfigurations={() => setActiveView("configurations")}
            weeklyArchives={weeklyActions.archives}
          />
        )}
      </main>

      {showNewJob && (
        <NewJobModal
          onClose={closeWorkspaceTab}
          onCreate={createJob}
          recipes={assemblyRecipes}
          jobs={jobs}
          ksidProfiles={ksidProfiles}
        />
      )}
      {showOldDataImport && (
        <OldDataImportModal
          onClose={() => setShowOldDataImport(false)}
          onBook={bookOldJob}
          jobs={jobs}
          ksidProfiles={ksidProfiles}
        />
      )}
      {selectedJob && (
        <JobDrawer
          job={selectedJob}
          jobs={jobs}
          recipes={assemblyRecipes}
          onClose={closeWorkspaceTab}
          onOpen={openJobTab}
          onUpdate={(change) => updateJob(selectedJob.id, change)}
          onDelete={() => deleteJob(selectedJob.id)}
          notify={notify}
        />
      )}
      {toast && (
        <div className="toast" role="status">
          <CheckCircle2 size={18} /> {toast}
        </div>
      )}
      <WeeklyNotepad
        state={weeklyActions}
        onChange={setWeeklyActions}
        meetingNotes={meetingNotes}
        onMeetingNotesChange={setMeetingNotes}
        customers={meetingCustomerOptions}
        preferredCustomer={selectedCustomer}
      />
    </div>
  );
}


const shortageReportColumns = [
  "Customer Name",
  "Job #",
  "KSID",
  "PN Name",
  "PN and Rev",
  "Issue KSP#",
  "KS Purchasing Team Comments",
];

function shortageReportDate(value: string) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  return match ? `${match[2]}/${match[3]}/${match[1]}` : "Not Set";
}

function downloadWeeklyReport(jobs: Job[]) {
  const today = chicagoDateKey();
  const date = new Date(`${today}T12:00:00Z`);
  const day = date.getUTCDay();
  date.setUTCDate(date.getUTCDate() + (day === 0 ? 0 : 7 - day));
  const weekEnd = dateKey(date);
  const openJobs = jobs.filter(
    (job) => job.status !== "Complete" && !job.excludeFromFollowUps,
  );
  const workbook = XLSX.utils.book_new();

  function makeRow(job: Job, shortages: ShortageItem[], note = "") {
    return [
      job.customer,
      job.jobNumber,
      job.ksid,
      job.pnName,
      [job.pn, job.rev ? `Rev ${job.rev}` : ""].filter(Boolean).join(" "),
      shortages.length
        ? shortages.map((item) =>
            `• ${item.kspNumber || "KSP# pending"} | ${item.pnNumber || "PN# pending"} | ${shortageReportDate(item.dueDate)}`,
          ).join("\n")
        : note,
      "",
    ];
  }

  function appendSheet(name: string, entries: [Job, ShortageItem[]][]) {
    const rows = [
      shortageReportColumns,
      ...entries.map(([job, shortages]) => makeRow(job, shortages)),
    ];
    const sheet = XLSX.utils.aoa_to_sheet(rows);
    sheet["!cols"] = [
      { wch: 26 }, { wch: 17 }, { wch: 17 },
      { wch: 30 }, { wch: 30 }, { wch: 75 }, { wch: 36 },
    ];
    // Keep multiple KSPs on one job row in a multiline Excel cell.
    for (let row = 1; row < rows.length; row += 1) {
      const cell = sheet[XLSX.utils.encode_cell({ r: row, c: 5 })];
      if (cell) cell.s = { alignment: { wrapText: true, vertical: "top" } };
      sheet["!rows"] ??= [];
      sheet["!rows"][row] = { hpt: Math.max(25, entries[row - 1][1].length * 18) };
    }
    sheet["!autofilter"] = { ref: sheet["!ref"]! };
    XLSX.utils.book_append_sheet(workbook, sheet, name);
  }

  for (const division of ["Commercial", "Aerospace"] as const) {
    const entries: [Job, ShortageItem[]][] = [];
    for (const job of openJobs.filter((item) => item.division === division)) {
      const pending = job.shortages.filter((item) => !item.complete && !item.customerSupplied);
      const inWindow = pending.filter((item) => !item.dueDate || item.dueDate <= weekEnd);
      if (inWindow.length) {
        inWindow.sort((a, b) =>
          (a.dueDate || "9999-12-31").localeCompare(b.dueDate || "9999-12-31"),
        );
        entries.push([job, inWindow]);
      }
    }
    entries.sort((a, b) =>
      (a[1][0].dueDate || "9999-12-31").localeCompare(b[1][0].dueDate || "9999-12-31")
      || a[0].customer.localeCompare(b[0].customer)
      || a[0].jobNumber.localeCompare(b[0].jobNumber, undefined, { numeric: true }),
    );
    appendSheet(division, entries);
  }

  const supplied: [Job, ShortageItem[]][] = openJobs
    .map((job): [Job, ShortageItem[]] => [
      job, job.shortages.filter((item) => !item.complete && item.customerSupplied && (!item.dueDate || item.dueDate <= weekEnd))
        .sort((a, b) => (a.dueDate || "9999-12-31").localeCompare(b.dueDate || "9999-12-31")),
    ])
    .filter(([, items]) => items.length > 0)
    .sort((a, b) => (a[1][0].dueDate || "9999-12-31").localeCompare(b[1][0].dueDate || "9999-12-31") || a[0].customer.localeCompare(b[0].customer));
  appendSheet("Customer Supplied", supplied);

  const needsReport = openJobs
    .filter((job) =>
      !job.noShortageList
      && job.shortages.length === 0
      && !job.workflowCompleted.includes("shortage-list")
      && /^\d{4}-\d{2}-\d{2}$/.test(job.createdDate)
      && !Number.isNaN(new Date(`${job.createdDate}T12:00:00Z`).getTime())
      && addBusinessDays(job.createdDate, 2) <= weekEnd,
    )
    .sort((a, b) => a.createdDate.localeCompare(b.createdDate));
  const needsRows = [
    shortageReportColumns,
    ...needsReport.map((job) => makeRow(
      job, [], `Needs Shortage List Waived or Completed | 2-day target: ${addBusinessDays(job.createdDate, 2)}`,
    )),
  ];
  const needsSheet = XLSX.utils.aoa_to_sheet(needsRows);
  needsSheet["!cols"] = [
    { wch: 26 }, { wch: 17 }, { wch: 17 },
    { wch: 30 }, { wch: 30 }, { wch: 75 }, { wch: 36 },
  ];
  needsSheet["!autofilter"] = { ref: needsSheet["!ref"]! };
  needsSheet["!rows"] = needsRows.map(() => ({ hpt: 32 }));
  XLSX.utils.book_append_sheet(workbook, needsSheet, "Need Shortage Report");

  const onScheduleColumns = [
    "Customer Name",
    "Job #",
    "KSID",
    "PN Name",
    "PN and Rev",
    "Project Creation Date",
    "Has Shortage Been Pulled",
    "PCB Dock Date Confirmed",
    "Krypton Dock Date",
  ];
  const onScheduleJobs = openJobs
    .filter((job) => {
      const dockDate = jobKryptonDockDate(job, jobs);
      return !dockDate || dockDate >= today;
    })
    .sort((a, b) =>
      (jobKryptonDockDate(a, jobs) || "9999-12-31").localeCompare(
        jobKryptonDockDate(b, jobs) || "9999-12-31",
      ) || a.customer.localeCompare(b.customer) ||
      a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }),
    );
  const onScheduleRows = [
    onScheduleColumns,
    ...onScheduleJobs.map((job) => [
      job.customer,
      job.jobNumber,
      job.ksid,
      job.pnName,
      [job.pn, job.rev ? `Rev ${job.rev}` : ""].filter(Boolean).join(" "),
      shortageReportDate(job.createdDate),
      job.noShortageList
        ? "Waived"
        : job.shortages.length > 0 || job.workflowCompleted.includes("shortage-list")
          ? "Yes"
          : "No",
      !isPartKit(job) && jobBuildLevel(job) === "PCBA"
        ? job.workflowCompleted.includes("fabrication-dock")
          ? "Yes"
          : "No"
        : "Not Applicable",
      shortageReportDate(jobKryptonDockDate(job, jobs)),
    ]),
  ];
  const onScheduleSheet = XLSX.utils.aoa_to_sheet(onScheduleRows);
  onScheduleSheet["!cols"] = [
    { wch: 26 }, { wch: 17 }, { wch: 17 }, { wch: 30 }, { wch: 30 },
    { wch: 22 }, { wch: 28 }, { wch: 28 }, { wch: 22 },
  ];
  onScheduleSheet["!autofilter"] = { ref: onScheduleSheet["!ref"]! };
  XLSX.utils.book_append_sheet(workbook, onScheduleSheet, "On Schedule Builds");
  downloadWrappedWorkbook(workbook, `Krypton-OOR-Weekly-Report-${today}.xlsx`);
}

function Overview({
  jobs,
  metrics,
  onOpen,
  onView,
  onWeeklyReport,
}: {
  jobs: Job[];
  metrics: {
    active: number;
    shortages: number;
    late: number;
    complete: number;
  };
  onOpen: (id: string) => void;
  onView: (view: View) => void;
  onWeeklyReport: () => void;
}) {
  const cards = [
    {
      label: "Active jobs",
      value: metrics.active,
      icon: FolderKanban,
      tone: "blue",
    },
    {
      label: "Past due",
      value: metrics.late,
      icon: AlertTriangle,
      tone: "red",
    },
    {
      label: "Completed",
      value: metrics.complete,
      icon: CheckCircle2,
      tone: "green",
    },
  ];
  const sorted = [...jobs].sort((a, b) =>
    effectiveDueDate(a).localeCompare(effectiveDueDate(b)),
  );
  return (
    <div className="view-stack">
      <div className="metric-grid">
        {cards.map((card) => {
          const Icon = card.icon;
          return (
            <article className="metric-card" key={card.label}>
              <span className={`metric-icon ${card.tone}`}>
                <Icon size={23} />
              </span>
              <span>
                <strong>{card.value}</strong>
                <small>{card.label}</small>
              </span>
            </article>
          );
        })}
      </div>
      <div className="panel" style={{ padding: 16 }}>
        <button className="button primary" type="button" onClick={onWeeklyReport}>
          <Download size={17} /> Weekly Report
        </button>
      </div>
      <div className="manufacturing-overview">
        <section className="panel job-register">
          <div className="panel-header">
            <div>
              <p className="section-kicker">Live register</p>
              <h2>Priority production jobs</h2>
            </div>
            <button className="text-link" onClick={() => onView("production")}>
              View board <ChevronRight size={16} />
            </button>
          </div>
          <JobTable allJobs={jobs} jobs={sorted.slice(0, 6)} onOpen={onOpen} />
        </section>
        <aside className="overview-rail">
          <section className="panel division-summary">
            <h3>Business sections</h3>
            <button onClick={() => onView("commercial")}>
              <span className="division-icon commercial">
                <Factory />
              </span>
              <span>
                <strong>Commercial</strong>
                <small>
                  {jobs.filter((job) => job.division === "Commercial" && job.status !== "Complete").length}{" "}
                  jobs ·{" "}
                  {
                    new Set(
                      jobs
                        .filter((job) => job.division === "Commercial")
                        .map((job) => job.customer),
                    ).size
                  }{" "}
                  customers
                </small>
              </span>
              <ChevronRight />
            </button>
            <button onClick={() => onView("aerospace")}>
              <span className="division-icon aerospace">
                <Gauge />
              </span>
              <span>
                <strong>Aerospace</strong>
                <small>
                  {jobs.filter((job) => job.division === "Aerospace" && job.status !== "Complete").length}{" "}
                  jobs ·{" "}
                  {
                    new Set(
                      jobs
                        .filter((job) => job.division === "Aerospace")
                        .map((job) => job.customer),
                    ).size
                  }{" "}
                  customers
                </small>
              </span>
              <ChevronRight />
            </button>
          </section>
          <section className="panel urgent-list">
            <h3>Next workflow deadlines</h3>
            {sorted.slice(0, 4).map((job) => (
              <button key={job.id} onClick={() => onOpen(job.id)}>
                <span
                  className={
                    daysUntil(effectiveDueDate(job)) <= 3
                      ? "urgent-dot"
                      : "due-dot"
                  }
                />
                <span>
                  <strong>Job #{job.jobNumber}</strong>
                  <small>
                    {job.customer} · {job.status}
                  </small>
                </span>
                <em
                  className={
                    daysUntil(effectiveDueDate(job)) <= 3 ? "urgent" : ""
                  }
                >
                  {dueCopy(effectiveDueDate(job))}
                </em>
              </button>
            ))}
          </section>
        </aside>
      </div>
    </div>
  );
}

function DivisionView({
  division,
  folders,
  jobs,
  customer,
  onCustomerChange,
  onOpen,
  onNew,
  onUpdateJob,
  notify,
}: {
  division: Division;
  folders: [string, Job[]][];
  jobs: Job[];
  customer: string | null;
  onCustomerChange: (customer: string | null) => void;
  onOpen: (id: string) => void;
  onNew: () => void;
  onUpdateJob: (id: string, change: Partial<Job>) => void;
  notify: (message: string) => void;
}) {
  const [folderStatus, setFolderStatus] = useState<"All" | JobStatus>("All");
  const [jobSearch, setJobSearch] = useState("");
  const jobExcelSelectionScope = customer ? JSON.stringify([division, customer]) : "";
  const [jobExcelSelectionModeKey, setJobExcelSelectionModeKey] = useState("");
  const jobExcelSelectionMode = Boolean(jobExcelSelectionScope) && jobExcelSelectionModeKey === jobExcelSelectionScope;
  const setJobExcelSelectionMode = (enabled: boolean) => setJobExcelSelectionModeKey(enabled ? jobExcelSelectionScope : "");
  const [selectedJobExcelIds, setSelectedJobExcelIds] = useState<string[]>([]);
  const [jobExcelCopying, setJobExcelCopying] = useState(false);
  const [showNoFollowUps, setShowNoFollowUps] = useState(false);
  const [noFollowUpIds, setNoFollowUpIds] = useState<string[]>([]);
  const [noFollowUpSearch, setNoFollowUpSearch] = useState("");
  const divisionJobs = folders.flatMap(([, items]) => items);
  const customerJobs = customer
    ? jobs.filter((job) => job.customer === customer && job.division === division)
    : [];
  const activeCustomerJobs = customerJobs.filter(
    (job) => job.status !== "Complete",
  );
  useEffect(() => {
    setSelectedJobExcelIds([]);
    setJobExcelSelectionMode(false);
  }, [customer, division]);

  async function exportCustomerOor() {
    if (!customer) return;
    try {
      const scheduleStatus = (job: Job) => ["Waiting on Parts", "Waiting for PCBAs", "Waiting for CCAs"].includes(job.status);
      const sheets = [false,true].map(production => {
        const items = activeCustomerJobs.filter(job => production ? !scheduleStatus(job) : scheduleStatus(job))
          .sort((a,b) => (jobKryptonDockDate(a,jobs)||"9999").localeCompare(jobKryptonDockDate(b,jobs)||"9999") || a.jobNumber.localeCompare(b.jobNumber,undefined,{numeric:true}));
        return items.map(job => {
          const latest = [...job.notes].sort((a,b) => (b.date+b.createdAt).localeCompare(a.date+a.createdAt))[0];
          const rev = job.rev.trim().replace(/^rev(?:ision)?\s*/i, "");
          const material = job.shortages.filter(item=>!item.complete).map(item=>({
            name: (item.pnNumber.trim() || "Manufacturer PN not set") + " (component)", date:item.dueDate
          }));
          if (!isPartKit(job) && jobBuildLevel(job)==="PCBA" && !job.pcbArrived) material.push({name:"PCB",date:job.pcbDockDate});
          const latestDate = material.map(item=>item.date).filter(Boolean).sort().at(-1);
          const lines = [];
          if (latestDate) lines.push("Longest lead item: " + [...new Set(material.filter(item=>item.date===latestDate).map(item=>item.name))].join(", ") + ". ETA: " + confirmationDateLabel(latestDate) + ".");
          const pending = [...new Set(material.filter(item=>!item.date).map(item=>item.name))];
          if(pending.length) lines.push("Outstanding material: " + pending.join(", ") + ". ETA: Pending.");
          if(!material.length) lines.push("Longest lead item: None outstanding.");
          const reference = "\nRefer to Project Confirmation Shortage List";
          const detail = excelReportText(lines.join("\n")).slice(0,32767-reference.length);
          const noteBudget = 32767 - detail.length - reference.length - 1;
          const comment = (latest?.text && noteBudget>0 ? latest.text.slice(0,noteBudget).replace(/[\uD800-\uDBFF]$/,"") + "\n" : "") + detail + reference;
          return [job.jobNumber, job.ksid, job.pnName, [job.pn, rev ? "Rev " + rev : ""].filter(Boolean).join(" "), job.quantity !== "" && Number.isFinite(Number(job.quantity)) ? Number(job.quantity) : job.quantity, job.poNumber, jobLevelType(job), ...(production ? [job.status] : []), oorExcelDate(jobKryptonDockDate(job,jobs)), comment];
        });
      });
      const date = chicagoDateKey();
      const filename = customer.replace(/[<>:"/\\|?*]/g, "_") + " OOR " + date + ".xlsx";
      const saved = await saveWorkbookBytes(brandedCustomerOor(customer,date,sheets),filename);
      if (saved) notify(customer + " OOR exported.");
    } catch { notify("Unable to save customer OOR. Please try again."); }
  }

  function openNoFollowUps() {
    if (!customer) return;
    setNoFollowUpIds(
      activeCustomerJobs
        .filter((job) => job.excludeFromFollowUps)
        .map((job) => job.id),
    );
    setNoFollowUpSearch("");
    setShowNoFollowUps(true);
  }

  function saveNoFollowUps() {
    activeCustomerJobs.forEach((job) =>
      onUpdateJob(job.id, {
        excludeFromFollowUps: noFollowUpIds.includes(job.id),
      }),
    );
    setShowNoFollowUps(false);
    notify(
      noFollowUpIds.length
        ? `${noFollowUpIds.length} ${customer} job${
            noFollowUpIds.length === 1 ? " is" : "s are"
          } hidden from Action Items and Follow Up List.`
        : `All ${customer} jobs can appear in Action Items and Follow Up List.`,
    );
  }

  async function toggleJobExcelFormat() {
    if (!jobExcelSelectionMode) {
      setSelectedJobExcelIds([]);
      setJobExcelSelectionMode(true);
      return;
    }
    await copyJobExcelFormat();
  }

  async function copyJobExcelFormat() {
    const selectedJobs = activeCustomerJobs
      .filter((job) => selectedJobExcelIds.includes(job.id))
      .sort((a, b) =>
        a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }),
      );
    if (!selectedJobs.length) {
      setSelectedJobExcelIds([]);
      setJobExcelSelectionMode(false);
      return;
    }
    const rows = selectedJobs.map((job) => {
      const latestNote = [...job.notes].sort((a, b) =>
        `${b.date}${b.createdAt}`.localeCompare(`${a.date}${a.createdAt}`),
      )[0];
      return {
        "Job#": job.jobNumber,
        KSID: job.ksid,
        "PN Name": job.pnName,
        "PN#": job.pn,
        REV: job.rev,
        QTY: job.quantity,
        "Level/Type": jobLevelType(job),
        "Krypton Dock Date": dateLabel(jobKryptonDockDate(job, jobs)),
        "Recent Note": latestNote?.text.replace(/\s+/g, " ").trim() ?? "",
      };
    });
    const headers = [
      "Job#",
      "KSID",
      "PN Name",
      "PN#",
      "REV",
      "QTY",
      "Level/Type",
      "Krypton Dock Date",
      "Recent Note",
    ] as const;
    const escapeCell = (value: string) =>
      value.replace(
        /[&<>]/g,
        (character) =>
          ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[character]!,
      );
    const html = `<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px"><thead><tr>${headers
      .map(
        (header) =>
          `<th style="border:1px solid #aab4c4;padding:8px;text-align:left;background:#e9eef6">${header}</th>`,
      )
      .join("")}</tr></thead><tbody>${rows
      .map(
        (row) =>
          `<tr>${headers
            .map(
              (header) =>
                `<td style="border:1px solid #aab4c4;padding:8px;vertical-align:top">${escapeCell(String(row[header]))}</td>`,
            )
            .join("")}</tr>`,
      )
      .join("")}</tbody></table>`;
    const plain = [
      headers.join("\t"),
      ...rows.map((row) => headers.map((header) => row[header]).join("\t")),
    ].join("\n");
    setJobExcelCopying(true);
    try {
      if (typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
        await navigator.clipboard.write([
          new ClipboardItem({
            "text/html": new Blob([html], { type: "text/html" }),
            "text/plain": new Blob([plain], { type: "text/plain" }),
          }),
        ]);
      } else {
        await navigator.clipboard.writeText(plain);
      }
      setSelectedJobExcelIds([]);
      setJobExcelSelectionMode(false);
      notify(`${selectedJobs.length} ${customer} job${selectedJobs.length === 1 ? "" : "s"} copied in Job Excel Format.`);
    } catch {
      notify("Copy was blocked by the browser. Please try again.");
    } finally {
      setJobExcelCopying(false);
    }
  }

  async function copyProductionAgenda() {
    const rows = divisionJobs
      .filter((job) => productionAgendaStatuses.includes(job.status))
      .sort((a, b) => kryptonDockDate(a).localeCompare(kryptonDockDate(b)))
      .map((job) => {
        const latestNote = [...job.notes].sort((a, b) =>
          `${b.date}${b.createdAt}`.localeCompare(`${a.date}${a.createdAt}`),
        )[0];
        return {
          "Customer Name": job.customer,
          "Job#": job.jobNumber,
          "PN#": job.pn,
          Status: job.status,
          "Krypton Dock Date": dateLabel(kryptonDockDate(job)),
          "Last Updated Note": latestNote?.text ?? "",
          "Last Note Date": dateLabel(latestNote?.date ?? ""),
        };
      });
    if (!rows.length) {
      notify(`No active ${division.toLowerCase()} production jobs to copy.`);
      return;
    }
    const headers = [
      "Customer Name",
      "Job#",
      "PN#",
      "Status",
      "Krypton Dock Date",
      "Last Updated Note",
      "Last Note Date",
    ] as const;
    const escapeCell = (value: string) =>
      value.replace(
        /[&<>]/g,
        (character) =>
          ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[character]!,
      );
    const html = `<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px"><thead><tr>${headers
      .map(
        (header) =>
          `<th style="border:1px solid #aab4c4;padding:8px;text-align:left;background:#e9eef6">${header}</th>`,
      )
      .join("")}</tr></thead><tbody>${rows
      .map(
        (row) =>
          `<tr>${headers
            .map(
              (header) =>
                `<td style="border:1px solid #aab4c4;padding:8px;vertical-align:top">${escapeCell(String(row[header]))}</td>`,
            )
            .join("")}</tr>`,
      )
      .join("")}</tbody></table>`;
    const plain = [
      headers.join("\t"),
      ...rows.map((row) => headers.map((header) => row[header]).join("\t")),
    ].join("\n");
    try {
      if (typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
        await navigator.clipboard.write([
          new ClipboardItem({
            "text/html": new Blob([html], { type: "text/html" }),
            "text/plain": new Blob([plain], { type: "text/plain" }),
          }),
        ]);
      } else {
        await navigator.clipboard.writeText(plain);
      }
      notify(
        `${division} Production Agenda copied to the clipboard.`,
      );
    } catch {
      notify("Copy was blocked by the browser. Please try again.");
    }
  }
  const normalizedSearch = jobSearch.trim().toLowerCase();
  const wildcardSearch = normalizedSearch.startsWith("*")
    ? normalizedSearch.slice(1)
    : normalizedSearch;
  const matchingJobs = (
    customer ? jobs.filter((job) => job.customer === customer) : jobs
  )
    .filter((job) => folderStatus === "All" || job.status === folderStatus)
    .filter((job) => {
      if (!wildcardSearch) return true;
      const searchable = [
        job.jobNumber,
        job.ksid,
        job.pnName,
        job.pn,
        job.rev,
        job.poNumber,
      ].map((value) => value.toLowerCase());
      return searchable.some((value) => value.includes(wildcardSearch));
    })
    .sort(
      (a, b) =>
        jobStatuses.indexOf(a.status) - jobStatuses.indexOf(b.status) ||
        a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }),
    );
  const onSchedule = matchingJobs.filter((job) => job.status === "Waiting on Parts");
  const onProduction = matchingJobs.filter(
    (job) => job.status !== "Waiting on Parts" && job.status !== "Complete",
  );
  const completed = matchingJobs.filter((job) => job.status === "Complete");
  const selectable = [...onSchedule, ...onProduction];
  const selectedCount = activeCustomerJobs.filter(job => selectedJobExcelIds.includes(job.id)).length;
  const selectionProps = customer && jobExcelSelectionMode ? {
    selectedIds: selectedJobExcelIds,
    onSelect: (id: string, checked: boolean) => setSelectedJobExcelIds(current => checked ? Array.from(new Set([...current,id])) : current.filter(value => value !== id)),
  } : {};
  return (
    <section className="view-stack">
      <div className="view-intro">
        <div>
          <h2>{customer ?? `All ${division} jobs`}</h2>
          <p>
            {customer
              ? `${division} customer sub-category`
              : `Overview of every ${division.toLowerCase()} job. Choose a customer from the left menu to narrow the list.`}
          </p>
        </div>
        <div className="view-intro-actions">
          <button className="button secondary" onClick={customer ? exportCustomerOor : copyProductionAgenda}>
            {customer ? <Download size={17} /> : <Copy size={17} />} {customer ? customer + " OOR" : "Copy Production Agenda"}
          </button>
          {customer && <button className={`button ${jobExcelSelectionMode ? "primary" : "secondary"}`} type="button" aria-pressed={jobExcelSelectionMode} title={jobExcelSelectionMode ? (selectedCount ? "Copy selected jobs and exit selection mode" : "Exit selection mode") : "Select jobs to copy"} onClick={toggleJobExcelFormat} disabled={jobExcelCopying}>
            <FileSpreadsheet size={17} /> Job Excel Format
          </button>}
          {customer && (
            <button className="button secondary" onClick={openNoFollowUps}>
              <Bell size={17} /> No Follow Ups
              {activeCustomerJobs.some((job) => job.excludeFromFollowUps) && (
                <span className="button-count">
                  {activeCustomerJobs.filter((job) => job.excludeFromFollowUps).length}
                </span>
              )}
            </button>
          )}
          <button className="button primary" onClick={onNew}>
            <Plus size={17} /> Add {division} job
          </button>
        </div>
      </div>
      {!folders.length ? (
        <div className="empty-state panel">
          <Folder size={30} />
          <h3>No customer sub-categories yet</h3>
          <p>Create the first {division.toLowerCase()} project to add one.</p>
        </div>
      ) : (
        <section className="panel job-register">
          <div className="panel-header">
            <div>
              <p className="section-kicker">{customer ?? `All ${division}`}</p>
              <h2>Jobs</h2>
            </div>
            <div className="folder-job-controls">
              <label className="job-search-control">
                Search jobs
                <span>
                  <Search size={15} />
                  <BufferedInput
                    value={jobSearch}
                    onChange={(event) => setJobSearch(event.target.value)}
                    placeholder="Job#, KSID, PN, Rev, PO# or *3847"
                  />
                </span>
              </label>
              <label>
                Status
                <select
                  value={folderStatus}
                  onChange={(event) =>
                    setFolderStatus(event.target.value as "All" | JobStatus)
                  }
                >
                  <option value="All">All statuses</option>
                  {jobStatuses.map((status) => (
                    <option key={status}>{status}</option>
                  ))}
                </select>
              </label>
              {customer && (
                <button
                  className="text-link"
                  onClick={() => {
                    onCustomerChange(null);
                    setFolderStatus("All");
                  }}
                >
                  Clear folder
                </button>
              )}
            </div>
          </div>
          {customer && jobExcelSelectionMode && <div className="inline-job-selection">
            <button className="button secondary small" type="button" onClick={() => setSelectedJobExcelIds(current => Array.from(new Set([...current,...selectable.map(job => job.id)])))} disabled={!selectable.length}>Select all shown</button>
            <button className="button secondary small" type="button" onClick={() => setSelectedJobExcelIds([])} disabled={!selectedCount}>Clear selection</button>
            <span aria-live="polite">{selectedCount} selected</span>
          </div>}
          <div className="job-status-section on-schedule-section">
            <div className="job-status-section-heading">
              <span><Clock3 size={17} /> On Schedule</span>
              <em>{onSchedule.length}</em>
            </div>
            <p>Jobs waiting on parts</p>
            <JobTable allJobs={jobs} jobs={onSchedule} onOpen={onOpen} {...selectionProps} />
          </div>
          <div className="job-status-section on-production-section">
            <div className="job-status-section-heading">
              <span><Factory size={17} /> On Production</span>
              <em>{onProduction.length}</em>
            </div>
            <p>All active production statuses</p>
            <JobTable allJobs={jobs} jobs={onProduction} onOpen={onOpen} {...selectionProps} />
          </div>
          <details className="completed-jobs-section">
            <summary>
              <span>
                <CheckCircle2 size={18} /> Completed
              </span>
              <em>{completed.length}</em>
            </summary>
            <div className="completed-jobs-content">
              <p>Completed jobs are kept in this section and excluded from Job Excel Format.</p>
              <JobTable allJobs={jobs} jobs={completed} onOpen={onOpen} />
            </div>
          </details>
        </section>
      )}
      {showNoFollowUps && customer && (
        <div
          className="modal-layer"
          onMouseDown={(event) =>
            event.target === event.currentTarget && setShowNoFollowUps(false)
          }
        >
          <section
            className="modal-card no-follow-ups-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="no-follow-ups-title"
          >
            <div className="modal-header">
              <div>
                <p className="section-kicker">{division} · {customer}</p>
                <h2 id="no-follow-ups-title">No Follow Ups</h2>
                <p>
                  Selected jobs will not appear in List of Action Items or the
                  Follow Up List.
                </p>
              </div>
              <button
                type="button"
                className="icon-button"
                aria-label="Close No Follow Ups"
                onClick={() => setShowNoFollowUps(false)}
              >
                <X />
              </button>
            </div>
            <div className="no-follow-ups-controls">
              <button
                type="button"
                className="button small secondary"
                onClick={() => setNoFollowUpIds(activeCustomerJobs.map((job) => job.id))}
              >
                SELECT ALL
              </button>
              <button
                type="button"
                className="button small secondary"
                onClick={() => setNoFollowUpIds([])}
              >
                DESELECT ALL
              </button>
              <label>
                <Search size={15} />
                <BufferedInput
                  value={noFollowUpSearch}
                  onChange={(event) => setNoFollowUpSearch(event.target.value)}
                  placeholder="Search Job#"
                />
              </label>
            </div>
            <div className="no-follow-ups-list">
              {activeCustomerJobs
                .filter((job) =>
                  job.jobNumber
                    .toLowerCase()
                    .includes(noFollowUpSearch.trim().toLowerCase()),
                )
                .sort((a, b) =>
                  a.jobNumber.localeCompare(b.jobNumber, undefined, {
                    numeric: true,
                  }),
                )
                .map((job) => (
                  <label key={job.id}>
                    <BufferedInput
                      type="checkbox"
                      checked={noFollowUpIds.includes(job.id)}
                      onChange={(event) =>
                        setNoFollowUpIds((current) =>
                          event.target.checked
                            ? Array.from(new Set([...current, job.id]))
                            : current.filter((id) => id !== job.id),
                        )
                      }
                    />
                    <span>
                      <strong>Job #{job.jobNumber}</strong>
                      <small>
                        {job.ksid || "No KSID"} · {job.pnName || job.pn || "No PN details"}
                      </small>
                    </span>
                  </label>
                ))}
            </div>
            <div className="modal-actions">
              <button
                type="button"
                className="button secondary"
                onClick={() => setShowNoFollowUps(false)}
              >
                Cancel
              </button>
              <button
                type="button"
                className="button primary"
                onClick={saveNoFollowUps}
              >
                Save No Follow Ups
              </button>
            </div>
          </section>
        </div>
      )}
    </section>
  );
}

function quoteTagClass(tag: RFQTag) {
  return `rfq-tag ${tag.toLowerCase().replaceAll(" ", "-")}`;
}

function DockAlertChart({
  alerts,
  onOpen,
}: {
  alerts: DockAlert[];
  onOpen: (id: string) => void;
}) {
  const categories: DockAlert["category"][] = [
    "Missing PCB Dock",
    "PCB Past Due",
  ];
  return (
    <section className="panel dock-alert-chart">
      <div className="panel-header">
        <div>
          <p className="section-kicker">PCB control</p>
          <h2>PCB dock exception chart</h2>
          <p>
            Jobs missing a PCB dock date or waiting on an overdue PCB arrival.
          </p>
        </div>
        <div className="dock-alert-counts">
          {categories.map((category) => (
            <span key={category}>
              <strong>
                {alerts.filter((alert) => alert.category === category).length}
              </strong>
              <small>{category}</small>
            </span>
          ))}
        </div>
      </div>
      {alerts.length ? (
        <div className="operational-table">
          <div className="operational-head dock-head">
            <span>Category</span>
            <span>Customer</span>
            <span>Job / KSID</span>
            <span>Outstanding</span>
            <span>Due date</span>
            <span />
          </div>
          {alerts.map((alert) => (
            <div className="operational-row dock-row" key={alert.id}>
              <span className="exception-tag">{alert.category}</span>
              <strong>{alert.customer}</strong>
              <span>
                Job #{alert.jobNumber}
                <small>{alert.ksid}</small>
              </span>
              <span>{alert.outstanding}</span>
              <span className={daysUntil(alert.dueDate) < 0 ? "urgent" : ""}>
                {dateLabel(alert.dueDate)}
                <small>{dueCopy(alert.dueDate)}</small>
              </span>
              <div className="row-actions">
                <button
                  className="icon-button"
                  aria-label="Open job workflow"
                  onClick={() => onOpen(alert.jobId)}
                >
                  <ChevronRight size={16} />
                </button>
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="clear-state">
          <CheckCircle2 size={20} /> No dock-date exceptions in this section.
        </div>
      )}
    </section>
  );
}

function ActionItemsView({
  items,
  deferredItems,
  jobs,
  onOpen,
  onDefer,
  onReturnToMain,
}: {
  items: ActionItem[];
  deferredItems: ActionItem[];
  jobs: Job[];
  onOpen: (id: string) => void;
  onDefer: (id: string, mode: FollowUpCadence) => void;
  onReturnToMain: (id: string) => void;
}) {
  const [dueFilter, setDueFilter] = useState<
    "all" | "past-due" | "due-today" | "due-tomorrow"
  >("all");
  const [customerFilter, setCustomerFilter] = useState("all");
  const customers = [...new Set(items.map((item) => item.customer))]
    .filter(Boolean)
    .sort((a, b) => a.localeCompare(b));
  const filteredItems = items.filter((item) => {
    if (customerFilter !== "all" && item.customer !== customerFilter) {
      return false;
    }
    if (dueFilter === "all") return true;
    if (!item.dueDate) return false;
    const days = daysUntil(item.dueDate);
    if (dueFilter === "past-due") return days < 0;
    if (dueFilter === "due-today") return days === 0;
    return days === 1;
  });
  const groupedByJob = filteredItems.reduce<Record<string, ActionItem[]>>((groups, item) => {
    (groups[item.jobId] ??= []).push(item);
    return groups;
  }, {});
  return (
    <section className="view-stack">
      <div className="view-intro">
        <div>
          <h2>List of Action Items</h2>
          <p>
            Overdue work and actions due within one day, sorted by division,
            customer, job, and due date.
          </p>
        </div>
        <span className="action-total">
          <AlertTriangle size={18} /> {filteredItems.length} shown
        </span>
      </div>
      <div className="action-filter-bar" role="group" aria-label="Filter action items by due date">
        <div className="action-due-filters">
          {([
            ["all", "All"],
            ["past-due", "Past Due"],
            ["due-tomorrow", "1 Day Until Due"],
            ["due-today", "Due Today"],
          ] as const).map(([value, label]) => (
            <button
              key={value}
              className={`button small ${dueFilter === value ? "primary" : "secondary"}`}
              onClick={() => setDueFilter(value)}
            >
              {label}
            </button>
          ))}
        </div>
        <label className="action-customer-filter">
          <span>Customer</span>
          <select
            value={customerFilter}
            onChange={(event) => setCustomerFilter(event.target.value)}
          >
            <option value="all">All Customers</option>
            {customers.map((customer) => (
              <option key={customer} value={customer}>
                {customer}
              </option>
            ))}
          </select>
        </label>
      </div>
      {(["Commercial", "Aerospace"] as Division[]).map((division) => {
        const divisionItems = filteredItems.filter(
          (item) => item.division === division,
        );
        const divisionGroups = Object.values(groupedByJob).filter(
          (group) => group[0]?.division === division,
        );
        return (
          <section className="panel action-division" key={division}>
            <div className="panel-header">
              <div>
                <p className="section-kicker">{division}</p>
                <h2>{division} action items</h2>
              </div>
              <span className="count-badge">{divisionGroups.length} jobs · {divisionItems.length} actions</span>
            </div>
            {divisionItems.length ? (
              <div className="operational-table">
                <div className="operational-head action-head grouped-action-head">
                  <span>Customer</span>
                  <span>Job #</span>
                  <span>KSID #</span>
                  <span>PN Name</span>
                  <span>PN</span>
                  <span>Actions needed</span>
                  <span>Next due</span>
                  <span>Follow-Up Later</span>
                  <span />
                </div>
                {divisionGroups.map((group) => {
                  const first = group[0];
                  const nextDue = [...group].sort((a, b) => {
                    if (!a.dueDate) return -1;
                    if (!b.dueDate) return 1;
                    return a.dueDate.localeCompare(b.dueDate);
                  })[0];
                  return (
                  <details
                    className={`operational-row action-row grouped-action-row ${
                      group.some((item) => daysUntil(item.dueDate) < 0)
                        ? "overdue"
                        : group.some((item) => daysUntil(item.dueDate) === 1)
                          ? "due-tomorrow"
                          : ""
                    }`}
                    key={first.jobId}
                  >
                    <summary>
                    <strong>{first.customer}</strong>
                    <span>#{first.jobNumber}</span>
                    <span>{first.ksid}</span>
                    <span>{jobs.find((job) => job.id === first.jobId)?.pnName || "Not set"}</span>
                    <span>{jobs.find((job) => job.id === first.jobId)?.pn || "Not set"}</span>
                    <span className="action-summary-copy">{group.length} action{group.length === 1 ? "" : "s"}<ChevronDown size={15} /></span>
                    <span className={daysUntil(nextDue.dueDate) < 0 ? "urgent" : ""}>
                      {dateLabel(nextDue.dueDate)}<small>{dueCopy(nextDue.dueDate)}</small>
                    </span>
                    <div className="action-defer-buttons" onClick={(event) => event.stopPropagation()}>
                      <button
                        type="button"
                        className="button secondary small"
                        onClick={() => onDefer(first.jobId, "weekly")}
                      >
                        Weekly Follow-Up
                      </button>
                      <button
                        type="button"
                        className="button secondary small"
                        onClick={() => onDefer(first.jobId, "three-day")}
                      >
                        3-Day Follow-Up
                      </button>
                    </div>
                    <div className="row-actions" onClick={(event) => event.stopPropagation()}>
                      <button
                        className="icon-button"
                        aria-label="Open job workflow"
                        onClick={() => onOpen(first.jobId)}
                      >
                        <ChevronRight size={16} />
                      </button>
                    </div>
                    </summary>
                    <div className="grouped-action-details">
                      {group.map((item) => (
                        <div key={item.id}>
                          <span>{item.outstanding}</span>
                          <span className={daysUntil(item.dueDate) < 0 ? "urgent" : ""}>{dateLabel(item.dueDate)} · {dueCopy(item.dueDate)}</span>
                        </div>
                      ))}
                    </div>
                  </details>
                  );
                })}
              </div>
            ) : (
              <div className="clear-state">
                <CheckCircle2 size={20} /> No action items match this filter.
              </div>
            )}
          </section>
        );
      })}
      {(["weekly", "three-day"] as FollowUpCadence[]).map((mode) => {
        const modeItems = deferredItems.filter((item) => {
          const job = jobs.find((candidate) => candidate.id === item.jobId);
          return job?.actionDeferralMode === mode;
        });
        const grouped = Object.values(
          modeItems.reduce<Record<string, ActionItem[]>>((groups, item) => {
            (groups[item.jobId] ??= []).push(item);
            return groups;
          }, {}),
        );
        return (
          <details
            className="panel action-division deferred-action-section collapsible-follow-up-section"
            key={mode}
          >
            <summary className="panel-header collapsible-follow-up-summary">
              <div>
                <p className="section-kicker">Follow Up Later</p>
                <h2>{mode === "weekly" ? "Next Week Follow Ups" : "3-Day Follow Ups"}</h2>
                <p>
                  These action items return to the main list on their scheduled
                  date and remain there until cleared or deferred again.
                </p>
              </div>
              <div className="collapsible-follow-up-summary-actions">
                <span className="count-badge">{grouped.length} jobs</span>
                <ChevronDown className="collapsible-follow-up-chevron" size={19} />
              </div>
            </summary>
            <div className="collapsible-follow-up-content">
              {grouped.length ? (
                <div className="deferred-action-list">
                  {grouped.map((group) => {
                    const first = group[0];
                    const job = jobs.find((candidate) => candidate.id === first.jobId);
                    return (
                      <article className="deferred-action-row" key={first.jobId}>
                        <button
                          type="button"
                          className="deferred-action-open"
                          onClick={() => onOpen(first.jobId)}
                        >
                          <span><strong>{first.customer}</strong><small>Job #{first.jobNumber} · KSID {first.ksid}</small><small>PN Name: {job?.pnName || "Not set"} · PN: {job?.pn || "Not set"}</small></span>
                          <span>{group.length} action{group.length === 1 ? "" : "s"}</span>
                          <span><small>Returns to main list</small><strong>{dateLabel(job?.actionDeferredUntil ?? "")}</strong></span>
                          <ChevronRight size={17} />
                        </button>
                        <button
                          type="button"
                          className="button secondary small return-to-main-button"
                          onClick={() => onReturnToMain(first.jobId)}
                        >
                          Return to Main List
                        </button>
                      </article>
                    );
                  })}
                </div>
              ) : (
                <div className="clear-state">
                  <CheckCircle2 size={20} /> No jobs are deferred to this section.
                </div>
              )}
            </div>
          </details>
        );
      })}
      <details className="panel classified-follow-ups collapsible-follow-up-section">
        <summary className="panel-header collapsible-follow-up-summary">
          <div>
            <p className="section-kicker">Job classifications</p>
            <h2>Recurring Follow-Up Jobs</h2>
            <p>All active jobs classified for Weekly or 3-Day follow-up.</p>
          </div>
          <div className="collapsible-follow-up-summary-actions">
            <span className="count-badge">
              {jobs.filter(
                (job) => job.status !== "Complete" && Boolean(job.followUpCadence),
              ).length} jobs
            </span>
            <ChevronDown className="collapsible-follow-up-chevron" size={19} />
          </div>
        </summary>
        <div className="classified-follow-up-grid collapsible-follow-up-content">
          {(["weekly", "three-day"] as FollowUpCadence[]).map((mode) => {
            const classified = jobs.filter(
              (job) => job.status !== "Complete" && job.followUpCadence === mode,
            );
            return (
              <div key={mode}>
                <h3>{mode === "weekly" ? "Weekly Follow-Ups" : "3-Day Follow-Ups"}</h3>
                {classified.map((job) => (
                  <div className="classified-follow-up-row" key={job.id}>
                    <button
                      type="button"
                      className="classified-job-open"
                      onClick={() => onOpen(job.id)}
                    >
                      <span><strong>{job.customer}</strong><small>Job #{job.jobNumber} · KSID {job.ksid}</small></span>
                      <ChevronRight size={16} />
                    </button>
                    <button
                      type="button"
                      className="button secondary small return-to-main-button"
                      onClick={() => onReturnToMain(job.id)}
                    >
                      Return to Main List
                    </button>
                  </div>
                ))}
                {!classified.length && <p>No jobs classified.</p>}
              </div>
            );
          })}
        </div>
      </details>
    </section>
  );
}

function FollowUpListView({
  items,
  onOpen,
  onUpdate,
  notify,
}: {
  items: FollowUpItem[];
  onOpen: (id: string) => void;
  onUpdate: (id: string, change: Partial<Job>) => void;
  notify: (message: string) => void;
}) {
  const [drafts, setDrafts] = useState<Record<string, string>>({});
  const [dates, setDates] = useState<Record<string, string>>({});

  function addFollowUpNote(event: FormEvent, item: FollowUpItem) {
    event.preventDefault();
    const text = drafts[item.job.id]?.trim();
    if (!text) return;
    const date = dates[item.job.id] || chicagoDateKey();
    onUpdate(item.job.id, {
      notes: [
        {
          id: makeId("note"),
          date,
          createdAt: new Date().toISOString(),
          text,
        },
        ...item.job.notes,
      ],
    });
    setDrafts((current) => ({ ...current, [item.job.id]: "" }));
    notify(`Follow-up note added to Job #${item.job.jobNumber}.`);
  }

  return (
    <section className="view-stack">
      <div className="view-intro">
        <div>
          <h2>Follow Up List</h2>
          <p>
            Active jobs with no note or whose most recent note is at least two
            days old. Add a fresh note to clear the job from this list.
          </p>
        </div>
        <span className="action-total follow-up-total">
          <StickyNote size={18} /> {items.length} need follow up
        </span>
      </div>
      {(["Commercial", "Aerospace"] as Division[]).map((division) => {
        const divisionItems = items.filter(
          (item) => item.job.division === division,
        );
        const customers = Object.entries(
          divisionItems.reduce<Record<string, FollowUpItem[]>>(
            (groups, item) => {
              (groups[item.job.customer] ??= []).push(item);
              return groups;
            },
            {},
          ),
        ).sort(([a], [b]) => a.localeCompare(b));
        return (
          <section className="panel follow-up-division" key={division}>
            <div className="panel-header">
              <div>
                <p className="section-kicker">{division}</p>
                <h2>{division} follow ups</h2>
              </div>
              <span className="count-badge">{divisionItems.length}</span>
            </div>
            {customers.length ? (
              <div className="follow-up-customers">
                {customers.map(([customer, customerItems]) => (
                  <section className="follow-up-customer" key={customer}>
                    <div className="follow-up-customer-title">
                      <Folder size={16} />
                      <strong>{customer}</strong>
                      <small>
                        {customerItems.length} job
                        {customerItems.length === 1 ? "" : "s"}
                      </small>
                    </div>
                    <div className="follow-up-job-list">
                      {customerItems.map((item) => (
                        <article className="follow-up-job" key={item.job.id}>
                          <div className="follow-up-job-summary">
                            <div>
                              <span className="follow-up-badge">
                                Need Follow Up
                              </span>
                              <h3>Job #{item.job.jobNumber}</h3>
                              <small>KSID #{item.job.ksid}</small>
                              <small>PN Name: {item.job.pnName || "Not set"}</small>
                              <small>PN: {item.job.pn || "Not set"}</small>
                            </div>
                            <div>
                              <small>Status</small>
                              <em
                                className={`production-status ${statusClass(item.job.status)}`}
                              >
                                {item.job.status}
                              </em>
                            </div>
                            <div>
                              <small>Follow-up due</small>
                              <strong>{dateLabel(item.followUpDueDate)}</strong>
                              <span className="urgent">
                                {dueCopy(item.followUpDueDate)}
                              </span>
                            </div>
                            <button
                              className="button secondary small"
                              onClick={() => onOpen(item.job.id)}
                            >
                              Open job <ChevronRight size={15} />
                            </button>
                          </div>
                          <div className="follow-up-last-note">
                            <small>Last note added</small>
                            {item.lastNote ? (
                              <>
                                <p>{item.lastNote.text}</p>
                                <span>{dateLabel(item.lastNote.date)}</span>
                              </>
                            ) : (
                              <p>No note has been added to this job.</p>
                            )}
                          </div>
                          <form
                            className="follow-up-note-form"
                            onSubmit={(event) => addFollowUpNote(event, item)}
                          >
                            <label>
                              Note date
                              <BufferedInput
                                type="date"
                                value={dates[item.job.id] || chicagoDateKey()}
                                onChange={(event) =>
                                  setDates((current) => ({
                                    ...current,
                                    [item.job.id]: event.target.value,
                                  }))
                                }
                              />
                            </label>
                            <label>
                              Add follow-up note
                              <BufferedTextarea
                                rows={2}
                                value={drafts[item.job.id] || ""}
                                onChange={(event) =>
                                  setDrafts((current) => ({
                                    ...current,
                                    [item.job.id]: event.target.value,
                                  }))
                                }
                                placeholder="Add the latest customer, material, or production update…"
                                required
                              />
                            </label>
                            <button className="button primary small">
                              <Plus size={15} /> Save note &amp; clear follow up
                            </button>
                          </form>
                        </article>
                      ))}
                    </div>
                  </section>
                ))}
              </div>
            ) : (
              <div className="clear-state">
                <CheckCircle2 size={20} /> No jobs need follow up.
              </div>
            )}
          </section>
        );
      })}
    </section>
  );
}

function JobTable({
  jobs,
  allJobs = jobs,
  onOpen,
  selectedIds,
  onSelect,
}: {
  jobs: Job[];
  allJobs?: Job[];
  onOpen: (id: string) => void;
  selectedIds?: string[];
  onSelect?: (id: string, checked: boolean) => void;
}) {
  return (
    <div className="job-table">
      <div className={onSelect ? "selectable-job-row selectable-job-header" : ""}>{onSelect && <span aria-hidden="true" />}<div className="job-table-head">
        <span>Job#</span>
        <span>KSID</span>
        <span>PN Name</span>
        <span>PN#</span>
        <span>Rev</span>
        <span>QTY</span>
        <span>PO#</span>
        <span>Level / Type</span>
        <span>Status</span>
        <span>Krypton Dock</span>
        <span />
      </div></div>
      {jobs.map((job) => (
        <div key={job.id} className={onSelect ? "selectable-job-row" : ""}>
          {onSelect && <input className="job-copy-checkbox" type="checkbox" aria-label={"Select Job #" + job.jobNumber} checked={selectedIds?.includes(job.id) ?? false} onChange={event => onSelect(job.id, event.target.checked)} />}
        <button
          className="job-table-row"
          onClick={() => onOpen(job.id)}
        >
          <span>
            <strong>#{job.jobNumber}</strong>
          </span>
          <span>{job.ksid || "—"}</span>
          <span>
            <strong>{job.pnName}</strong>
          </span>
          <span>{job.pn || "—"}</span>
          <span>{job.rev || "—"}</span>
          <span>{job.quantity || "—"}</span>
          <span>{job.poNumber || "—"}</span>
          <span className="job-level-type">
            <b className={`build-level-badge ${jobBuildLevel(job).toLowerCase()}`}>
              {isPartKit(job) ? "Part Kit" : jobBuildLevel(job)}
            </b>
            {!isPartKit(job) && <small>{job.projectType}</small>}
          </span>
          <span>
            <em className={`production-status ${statusClass(job.status)}`}>
              {job.status}
            </em>
          </span>
          <span
            className={daysUntil(jobKryptonDockDate(job, allJobs)) <= 3 ? "urgent" : ""}
          >
            <strong>{dateLabel(jobKryptonDockDate(job, allJobs))}</strong>
            <small>Krypton Dock Date</small>
          </span>
          <ChevronRight size={17} />
        </button></div>
      ))}
      {!jobs.length && (
        <div className="empty-table">No jobs match this view.</div>
      )}
    </div>
  );
}

// Kept temporarily for compatibility with saved links from the former page.
// eslint-disable-next-line @typescript-eslint/no-unused-vars
function ShortagesView({
  jobs,
  onOpen,
  updateJob,
  notify,
}: {
  jobs: Job[];
  onOpen: (id: string) => void;
  updateJob: (id: string, change: Partial<Job>) => void;
  notify: (message: string) => void;
}) {
  const [jobId, setJobId] = useState(jobs[0]?.id ?? "");
  const [scanState, setScanState] = useState("");
  const fileRef = useRef<HTMLInputElement>(null);
  const job = jobs.find((item) => item.id === jobId);
  async function upload(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file || !job) return;
    setScanState(
      file.type.startsWith("image/")
        ? "Scanning shortage screenshot…"
        : "Reading shortage spreadsheet…",
    );
    try {
      const items = await parseShortageFile(file);
      updateJob(job.id, {
        shortages: mergeImportedShortages(job, items),
        noShortageList: false,
        allPartsReceivedDate: "",
        status: job.status === "Kitting" ? "Waiting on Parts" : job.status,
        workflowCompleted: job.workflowCompleted.filter(
          (item) => item !== "shortage-list",
        ),
      });
      setScanState(
        `${items.length} row${items.length === 1 ? "" : "s"} added. Red fields need manual completion.`,
      );
      notify(
        `${items.length} shortage item${items.length === 1 ? "" : "s"} imported.`,
      );
    } catch {
      setScanState(
        "The upload could not be scanned. Add the rows manually below.",
      );
      notify(
        "That spreadsheet could not be read. Use columns KSP#, PN#, and Due Date.",
      );
    }
    event.target.value = "";
  }
  return (
    <section className="view-stack">
      <div className="view-intro">
        <div>
          <h2>Shortage list control</h2>
          <p>Track KSP#, PN#, due dates, and receipt completion by job.</p>
        </div>
        <button
          className="button secondary"
          onClick={() => fileRef.current?.click()}
          disabled={!job}
        >
          <Upload size={17} /> Upload Excel or photo
        </button>
      </div>
      <div className="shortage-job-select panel">
        <label>
          Job
          <select
            value={jobId}
            onChange={(event) => setJobId(event.target.value)}
          >
            {jobs.map((item) => (
              <option key={item.id} value={item.id}>
                #{item.jobNumber} · {item.customer} · {item.pnName}
              </option>
            ))}
          </select>
        </label>
        <span>
          <FileSpreadsheet size={18} /> Headers: KSP#, PN#, Due Date
        </span>
        <BufferedInput
          ref={fileRef}
          type="file"
          accept=".xlsx,.xls,.csv,image/*"
          hidden
          onChange={upload}
        />
      </div>
      {scanState && (
        <div className="scan-message">
          <ImageIcon size={16} /> {scanState}
        </div>
      )}
      {job ? (
        <ShortageEditor
          job={job}
          jobs={jobs}
          onUpdate={(change) => updateJob(job.id, change)}
          onOpen={() => onOpen(job.id)}
          notify={notify}
        />
      ) : (
        <div className="empty-state panel">
          Create a job before adding shortages.
        </div>
      )}
    </section>
  );
}

function ShortageEditor({
  job,
  jobs = [job],
  onUpdate,
  onOpen,
  notify,
}: {
  job: Job;
  jobs?: Job[];
  onUpdate: (change: Partial<Job>) => void;
  onOpen?: () => void;
  notify: (message: string) => void;
}) {
  const [ksp, setKsp] = useState("");
  const [pn, setPn] = useState("");
  const [quantity, setQuantity] = useState("");
  const [due, setDue] = useState("");
  const [comments, setComments] = useState("");
  const [shortagePaste, setShortagePaste] = useState("");
  const [pasteMessage, setPasteMessage] = useState("");
  const allComplete =
    job.noShortageList ||
    (job.shortages.length > 0 && job.shortages.every((item) => item.complete));
  function toggle(item: ShortageItem) {
    const isAssemblyJob = job.buildLevel === "CCA" || job.buildLevel === "LRU";
    const updated = job.shortages.map((current) =>
      current.id === item.id
        ? { ...current, complete: !current.complete }
        : current,
    );
    const nowAllComplete =
      updated.length > 0 && updated.every((current) => current.complete);
    onUpdate({
      shortages: updated,
      allPartsReceivedDate: nowAllComplete
        ? job.allPartsReceivedDate || chicagoDateKey()
        : "",
      status: nowAllComplete
        ? isAssemblyJob
          ? job.status
          : job.pcbArrived
            ? "Kitting"
            : job.status
        : !isAssemblyJob && job.status === "Kitting"
          ? "Waiting on Parts"
          : job.status,
      workflowCompleted: nowAllComplete
        ? Array.from(new Set([...job.workflowCompleted, "shortage-list"]))
        : job.workflowCompleted.filter((item) => item !== "shortage-list"),
      noShortageList: false,
    });
  }
  function setNoShortageList(enabled: boolean) {
    const isAssemblyJob = job.buildLevel === "CCA" || job.buildLevel === "LRU";
    const listedPartsComplete =
      job.shortages.length > 0 && job.shortages.every((item) => item.complete);
    onUpdate({
      noShortageList: enabled,
      allPartsReceivedDate: enabled
        ? job.allPartsReceivedDate || chicagoDateKey()
        : listedPartsComplete
          ? job.allPartsReceivedDate || chicagoDateKey()
          : "",
      status: enabled
        ? isAssemblyJob
          ? job.status
          : job.pcbArrived
            ? "Kitting"
            : job.status
        : !isAssemblyJob && job.status === "Kitting" && !listedPartsComplete
          ? "Waiting on Parts"
          : job.status,
      workflowCompleted: enabled || listedPartsComplete
        ? Array.from(new Set([...job.workflowCompleted, "shortage-list"]))
        : job.workflowCompleted.filter((item) => item !== "shortage-list"),
    });
    notify(
      enabled
        ? isPartKit(job) ? "Part Kit job complete." : isAssemblyJob
          ? "No Shortage List required. Mechanical hardware marked available."
          : "No Shortage List required. Job moved to Kitting."
        : "Shortage List tracking reopened.",
    );
  }
  function updateItem(id: string, change: Partial<ShortageItem>) {
    const refreshAutomaticRules =
      Object.prototype.hasOwnProperty.call(change, "dueDate") ||
      Object.prototype.hasOwnProperty.call(change, "customerSupplied");
    const shortages = job.shortages.map((item) => {
      if (item.id !== id) return item;
      const updated = {
        ...item,
        ...change,
      };
      return refreshAutomaticRules
        ? applyShortageAutomation(updated, job)
        : updated;
    });
    onUpdate({ shortages });
  }
  function finishCommentEdit(id: string, value: string) {
    const comments = reconcileObsoleteComment(value);
    if (job.shortages.find((item) => item.id === id)?.comments === comments) return;
    onUpdate({
      shortages: job.shortages.map((item) =>
        item.id === id ? { ...item, comments } : item,
      ),
    });
  }
  function add(event: FormEvent) {
    event.preventDefault();
    if (!ksp && !pn) return;
    const newItem: ShortageItem = {
      id: makeId("shortage"),
      kspNumber: ksp,
      pnNumber: pn,
      quantity,
      dueDate: due,
      comments,
      customerSupplied: false,
      complete: false,
    };
    onUpdate({
      noShortageList: false,
      allPartsReceivedDate: "",
      status: job.status === "Kitting" ? "Waiting on Parts" : job.status,
      workflowCompleted: job.workflowCompleted.filter(
        (item) => item !== "shortage-list",
      ),
      shortages: mergeImportedShortages(job, [newItem]),
    });
    setKsp("");
    setPn("");
    setQuantity("");
    setDue("");
    setComments("");
    notify("Shortage item added.");
  }
  const datedOpenItems = job.shortages.filter(
    (item) => !item.complete && item.dueDate,
  );
  const longestShortageDate = latestDate(
    datedOpenItems.map((item) => item.dueDate),
  );
  const longestLeadItems = datedOpenItems.filter(
    (item) => item.dueDate === longestShortageDate,
  );
  const hasPendingComment = (item: ShortageItem) => /\bpending\b/i.test(item.comments);
  const requiresCustomerAction = (item: ShortageItem) =>
    shortagePastProjectDueDate(item, job.customerDueDate, job.dueDate);
  async function copyCustomerTable() {
    const rows = job.shortages.filter((item) => !item.complete).map((item) => ({
      pn: item.pnNumber,
      qty: item.quantity,
      due: item.dueDate ? dateLabel(item.dueDate) : "Not Set",
      comments: item.comments,
      className: hasPendingComment(item) ? "pending" : hasObsoleteComment(item.comments)
        ? "obsolete"
        : item.customerSupplied
          ? "customer-supplied"
          : requiresCustomerAction(item)
            ? "dock-impact"
            : "",
    }));
    const rowBackground = (row: typeof rows[number]) => row.className === "pending" ? "#fff2a8" : row.className === "customer-supplied" ? "#dbeafe" : row.className === "dock-impact" || row.className === "obsolete" ? "#fee2e2" : "#ffffff";
    const tableHtml = `<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px"><thead><tr>${["PN#", "QTY", "DUE DATE", "Additional Comments"].map((value) => `<th style="border:1px solid #aab4c4;padding:8px;text-align:left;background:#e9eef6">${value}</th>`).join("")}</tr></thead><tbody>${rows.map((row) => `<tr style="background:${rowBackground(row)}">${[row.pn, row.qty, row.due, row.comments].map((value) => `<td style="border:1px solid #aab4c4;padding:8px;background-color:${rowBackground(row)}" bgcolor="${rowBackground(row)}">${String(value).replace(/[&<>]/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[char]!)}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
    const pcbDate = job.pcbDockDate ? confirmationDateLabel(job.pcbDockDate) : "";
    const dock = jobKryptonDockDate(job, jobs);
    const dockDate = dock ? confirmationDateLabel(dock) : "";
    const pcbApplicable = !isPartKit(job) && jobBuildLevel(job) === "PCBA";
    const shortageReview = "This is the shortage list for this project. Please review and provide any necessary comments on the HIGHLIGHTED ITEMS. Components that are not highlighted do not affect the dock date.";
    const longestLeadDock = dockDate ? "Based on the longest lead item, Krypton's Dock Date will be " + dockDate + "." : "Krypton's Dock Date is not yet set.";
    const productionDock = dockDate ? "Based on the remaining production turn time, Krypton's Dock Date will be " + dockDate + "." : "Krypton's Dock Date is not yet set.";
    let intro: string;
    if (pcbApplicable && allComplete && job.pcbArrived) {
      intro = "Shortage list is completed and PCBs have been received! All materials are available for assembly. " + productionDock;
    } else if (pcbApplicable && allComplete) {
      intro = "Shortage list is completed! " + (pcbDate ? "PCBs are to arrive on " + pcbDate + "." : "PCB arrival date is not yet set.") + " " + longestLeadDock;
    } else if (pcbApplicable && job.pcbArrived) {
      intro = "PCBs have been received! " + shortageReview + " " + longestLeadDock;
    } else if (pcbApplicable) {
      intro = shortageReview + " " + (pcbDate ? "PCBs are expected to arrive on " + pcbDate + "." : "PCB arrival date is not yet set.") + " " + longestLeadDock;
    } else if (allComplete) {
      intro = "Shortage list is completed! " + (isPartKit(job)
        ? (dockDate ? "Krypton's Dock Date is " + dockDate + "." : "Krypton's Dock Date is not yet set.")
        : productionDock);
    } else {
      intro = shortageReview + " " + longestLeadDock;
    }
    // Keep both clipboard representations as a single paragraph. A completed
    // shortage list has no table; only actual outstanding items are included.
    const showTable = !allComplete && rows.length > 0;
    const html = "<p style='font-family:Arial,sans-serif;font-size:13px'>" + escapeEmailHtml(intro).replace("HIGHLIGHTED ITEMS", "<strong>HIGHLIGHTED ITEMS</strong>") + "</p>" + (showTable ? tableHtml : "");
    const plain = intro + (showTable ? ["", "", "PN#\tQTY\tDUE DATE\tAdditional Comments", ...rows.map((row) => [row.pn, row.qty, row.due, row.comments].join("\t"))].join("\n") : "");
    try {
      if (typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
        await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }), "text/plain": new Blob([plain], { type: "text/plain" }) })]);
      } else {
        await navigator.clipboard.writeText(plain);
      }
      notify("Customer shortage table copied to the clipboard.");
    } catch {
      notify("Copy was blocked by the browser. Select the table and copy it manually.");
    }
  }
  function importPastedShortages(text = shortagePaste) {
    try {
      const items = shortageItemsFromClipboard(text);
      if (!items.length) {
        setPasteMessage(
          "No shortage rows were detected. Include the Excel header row and try again.",
        );
        return;
      }
      onUpdate({
        shortages: mergeImportedShortages(job, items),
        noShortageList: false,
        allPartsReceivedDate: "",
        status: job.status === "Kitting" ? "Waiting on Parts" : job.status,
        workflowCompleted: job.workflowCompleted.filter(
          (item) => item !== "shortage-list",
        ),
      });
      setShortagePaste(text);
      setPasteMessage(
        `${items.length} pasted shortage row${items.length === 1 ? "" : "s"} added.`,
      );
      notify(
        `${items.length} shortage item${items.length === 1 ? "" : "s"} pasted from Excel.`,
      );
    } catch {
      setPasteMessage(
        "The pasted table could not be read. Include the Excel header row and try again.",
      );
    }
  }
  function removeItem(id: string) {
    const shortages = job.shortages.filter((item) => item.id !== id);
    const nowAllComplete =
      shortages.length > 0 && shortages.every((item) => item.complete);
    onUpdate({
      shortages,
      allPartsReceivedDate: nowAllComplete
        ? job.allPartsReceivedDate || chicagoDateKey()
        : "",
      status: nowAllComplete
        ? job.pcbArrived
          ? "Kitting"
          : job.status
        : job.status === "Kitting"
          ? "Waiting on Parts"
          : job.status,
      workflowCompleted: nowAllComplete
        ? Array.from(new Set([...job.workflowCompleted, "shortage-list"]))
        : job.workflowCompleted.filter((item) => item !== "shortage-list"),
    });
  }
  function removeAllItems() {
    if (!job.shortages.length) return;
    if (!window.confirm(
      `Delete all ${job.shortages.length} shortage components from Job #${job.jobNumber}? This cannot be undone.`,
    )) return;
    onUpdate({
      shortages: [],
      noShortageList: false,
      allPartsReceivedDate: "",
      status: job.status === "Kitting" ? "Waiting on Parts" : job.status,
      workflowCompleted: job.workflowCompleted.filter(
        (item) => item !== "shortage-list",
      ),
    });
    notify("All shortage components deleted.");
  }
  return (
    <section className="panel shortage-editor">
      <div className="panel-header">
        <div>
          <p className="section-kicker">Job #{job.jobNumber}</p>
          <h2>{job.pnName}</h2>
        </div>
        <div className={`shortage-progress ${allComplete ? "complete" : ""}`}>
          <PackageCheck size={18} />
          <span>
            <strong>
              {job.shortages.filter((item) => item.complete).length}/
              {job.shortages.length}
            </strong>
            <small>received</small>
          </span>
        </div>
      </div>
      <label className="no-shortage-toggle">
        <BufferedInput
          type="checkbox"
          checked={job.noShortageList}
          onChange={(event) => setNoShortageList(event.target.checked)}
        />
        <span>
          <strong>NO SHORTAGE LIST</strong>
          <small>
            Nothing is outstanding. Mark the shortage step complete and move
            {isPartKit(job) ? "this Part Kit job to Complete." : "this job to Kitting."}
          </small>
        </span>
      </label>
      <label className="all-parts-received">
        All Parts Received
        <BufferedInput
          type="date"
          value={job.allPartsReceivedDate}
          onChange={(event) => onUpdate({ allPartsReceivedDate: event.target.value })}
        />
        <small>
          This date fills automatically, but you can correct or enter it manually.
        </small>
      </label>
      {!job.noShortageList && (
        <>
          <div className="shortage-summary-bar">
            <div>
              <strong>Longest lead-time item</strong>
              {longestLeadItems.length ? (
                <span>{longestLeadItems.map((item) => item.pnNumber || item.kspNumber).join(", ")} · {dateLabel(longestShortageDate)} {!isPartKit(job) && <>· PCB Dock {dateLabel(job.pcbDockDate)} </>}· Krypton Dock {dateLabel(kryptonDockDate(job))}</span>
              ) : <span>No dated open component lead time.</span>}
            </div>
            <div className="shortage-summary-actions">
              <button className="button secondary small" type="button" onClick={copyCustomerTable}>
                <Copy size={15} /> Copy Customer Table
              </button>
              <button
                className="button danger-button small"
                type="button"
                onClick={removeAllItems}
                disabled={!job.shortages.length}
              >
                <Trash2 size={15} /> Delete All Components
              </button>
            </div>
          </div>
          <form className="shortage-add" onSubmit={add}>
            <label>
              KSP#
              <BufferedInput
                value={ksp}
                onChange={(event) => setKsp(event.target.value)}
                placeholder="KSP-0000"
              />
            </label>
            <label>
              PN#
              <BufferedInput
                value={pn}
                onChange={(event) => setPn(event.target.value)}
                placeholder="Part number"
              />
            </label>
            <label>
              QTY
              <BufferedInput
                value={quantity}
                onChange={(event) => setQuantity(event.target.value)}
                placeholder="Quantity"
              />
            </label>
            <label>
              Due Date
              <BufferedInput type="date" value={due} onChange={(event) => setDue(event.target.value)} />
            </label>
            <label className="shortage-comments-field">
              Additional Comments
              <BufferedInput
                value={comments}
                onChange={(event) => setComments(event.target.value)}
                placeholder="Supplier update, hold reason, or details"
              />
            </label>
            <button className="button primary">
              <Plus size={16} /> Add
            </button>
          </form>
          <details className="excel-paste-disclosure">
            <summary>
              <span>
                <FileSpreadsheet size={16} />
                <strong>Paste shortage table from Excel</strong>
              </span>
              <small>Click to expand or collapse</small>
              <ChevronDown size={16} aria-hidden="true" />
            </summary>
            <div className="excel-paste-import shortage-paste-import">
              <div>
                <small>
                  Copy the headers and rows in Excel, then press CTRL+V here.
                  Recognized due-date words are ignored unless they say CUSTOMER
                  SUPPLIED or OBSOLETE.
                </small>
                {pasteMessage && <em>{pasteMessage}</em>}
              </div>
              <BufferedTextarea
                aria-label="Paste Excel shortage table"
                value={shortagePaste}
                onChange={(event) => setShortagePaste(event.target.value)}
                onPaste={(event) => {
                  const text = event.clipboardData.getData("text/plain");
                  if (!text) return;
                  event.preventDefault();
                  importPastedShortages(text);
                }}
                placeholder={'KS Part No.\tManufacturer Part No.\tShortage QTY\tDue Date'}
                rows={3}
              />
              <button
                type="button"
                className="button secondary small"
                onClick={() => importPastedShortages()}
                disabled={!shortagePaste.trim()}
              >
                <FileSpreadsheet size={15} /> Import pasted shortages
              </button>
            </div>
          </details>
          <div className="shortage-table">
            <div className="shortage-head">
              <span>Received</span>
              <span>KSP#</span>
              <span>PN#</span>
              <span>QTY</span>
              <span>Due date</span>
              <span>Customer supply</span>
              <span>Additional comments</span>
              <span />
            </div>
            {job.shortages.map((item) => (
              <div
                className={`shortage-row ${item.complete ? "checked" : ""} ${
                  hasPendingComment(item) ? "pending-row" : hasObsoleteComment(item.comments)
                    ? "obsolete-row"
                    : item.customerSupplied
                      ? "customer-supplied-row"
                      : requiresCustomerAction(item)
                        ? "dock-impact-row"
                        : ""
                }`}
                key={item.id}
              >
                <button
                  className="check-button"
                  aria-label={`Mark ${item.pnNumber} ${item.complete ? "not received" : "received"}`}
                  onClick={() => toggle(item)}
                >
                  {item.complete && <Check size={15} />}
                </button>
                <BufferedInput
                  className={!item.kspNumber ? "missing-shortage" : ""}
                  aria-label="KSP number"
                  value={item.kspNumber}
                  onChange={(event) =>
                    updateItem(item.id, { kspNumber: event.target.value })
                  }
                  placeholder="★ KSP#"
                />
                <BufferedInput
                  className={!item.pnNumber ? "missing-shortage" : ""}
                  aria-label="Part number"
                  value={item.pnNumber}
                  onChange={(event) =>
                    updateItem(item.id, { pnNumber: event.target.value })
                  }
                  placeholder="★ PN#"
                />
                <BufferedInput
                  className={!item.quantity ? "missing-shortage" : ""}
                  aria-label="Shortage quantity"
                  value={item.quantity}
                  onChange={(event) =>
                    updateItem(item.id, { quantity: event.target.value })
                  }
                  placeholder="★ QTY"
                />
                <div className="shortage-due-control">
                  <BufferedInput
                    className={!item.dueDate ? "missing-shortage" : !item.complete && daysUntil(item.dueDate) < 0 ? "urgent-input" : ""}
                    aria-label="Shortage due date"
                    type="date"
                    value={item.dueDate}
                    onChange={(event) =>
                      updateItem(item.id, { dueDate: event.target.value })
                    }
                  />
                </div>
                <label className="shortage-supply-control">
                  <BufferedInput
                    type="checkbox"
                    aria-label={`Customer supplied ${item.pnNumber || item.kspNumber || "shortage item"}`}
                    checked={item.customerSupplied}
                    onChange={(event) =>
                      updateItem(item.id, {
                        customerSupplied: event.target.checked,
                      })
                    }
                  />
                  <span>
                    {item.customerSupplied ? "CUSTOMER SUPPLIED" : "No"}
                  </span>
                </label>
                <BufferedInput
                  aria-label="Shortage comments"
                  value={item.comments}
                  onChange={(event) =>
                    updateItem(item.id, { comments: event.target.value })
                  }
                  onBlur={(event) =>
                    finishCommentEdit(item.id, event.target.value)
                  }
                  placeholder="Additional comments (optional)"
                />
                <button
                  className="icon-button"
                  aria-label="Delete shortage item"
                  onClick={() => removeItem(item.id)}
                >
                  <Trash2 size={15} />
                </button>
              </div>
            ))}
            {!job.shortages.length && (
              <div className="empty-table">
                No shortage items. Add one or upload an Excel list.
              </div>
            )}
          </div>
        </>
      )}
      {job.noShortageList && (
        <div className="no-shortage-complete">
          <CheckCircle2 size={18} /> Shortage List complete — no parts are
          outstanding.
        </div>
      )}
      {onOpen && (
        <button className="text-link shortage-open" onClick={onOpen}>
          Open full job workflow <ChevronRight size={16} />
        </button>
      )}
    </section>
  );
}

function WeeklyNotepad({
  state,
  onChange,
  meetingNotes,
  onMeetingNotesChange,
  customers,
  preferredCustomer,
}: {
  state: WeeklyActionsState;
  onChange: (state: WeeklyActionsState) => void;
  meetingNotes: MeetingNote[];
  onMeetingNotesChange: (notes: MeetingNote[]) => void;
  customers: MeetingCustomerOption[];
  preferredCustomer: string | null;
}) {
  const [open, setOpen] = useState(false);
  const [mode, setMode] = useState<"weekly" | "meetings">("weekly");
  const [draft, setDraft] = useState("");
  const [meetingDraft, setMeetingDraft] = useState("");
  const today = chicagoDateKey();
  const [meetingDate, setMeetingDate] = useState(today);
  const [meetingCustomerKey, setMeetingCustomerKey] = useState("");
  const [selectedWeekStart, setSelectedWeekStart] = useState(
    state.current.weekStart,
  );
  const selectedWeek =
    selectedWeekStart === state.current.weekStart
      ? state.current
      : state.archives.find(
          (week) => week.weekStart === selectedWeekStart,
        ) ?? workWeekFromStart(selectedWeekStart);
  const defaultDay = selectedWeek.days.find((day) => day.date === today)?.date;
  const [selectedDate, setSelectedDate] = useState(
    defaultDay ?? selectedWeek.days[0]?.date ?? "",
  );

  const selectedDay =
    selectedWeek.days.find((day) => day.date === selectedDate) ??
    selectedWeek.days[0];
  const openTaskCount = state.current.days.reduce(
    (total, day) =>
      total + day.tasks.filter((task) => !task.complete).length,
    0,
  );
  const meetingNotesForDate = meetingNotes
    .filter((note) => note.date === meetingDate)
    .sort((a, b) => b.createdAt.localeCompare(a.createdAt));

  useEffect(() => {
    const preferred = customers.find(
      (option) => option.customer === preferredCustomer,
    );
    const currentStillExists = customers.some(
      (option) => `${option.division}|${option.customer}` === meetingCustomerKey,
    );
    if (preferred) {
      setMeetingCustomerKey(`${preferred.division}|${preferred.customer}`);
    } else if (!currentStillExists) {
      const first = customers[0];
      setMeetingCustomerKey(first ? `${first.division}|${first.customer}` : "");
    }
  }, [customers, preferredCustomer, meetingCustomerKey]);

  function moveWeek(direction: number) {
    const nextStart = shiftWorkWeek(selectedWeek.weekStart, direction);
    const nextWeek =
      nextStart === state.current.weekStart
        ? state.current
        : state.archives.find((week) => week.weekStart === nextStart) ??
          workWeekFromStart(nextStart);
    setSelectedWeekStart(nextStart);
    setSelectedDate(nextWeek.days[0]?.date ?? "");
  }

  function returnToCurrentWeek() {
    setSelectedWeekStart(state.current.weekStart);
    setSelectedDate(
      state.current.days.find((day) => day.date === today)?.date ??
        state.current.days[0]?.date ??
        "",
    );
  }

  function updateDay(
    date: string,
    update: (tasks: WeeklyTask[]) => WeeklyTask[],
  ) {
    const updatedWeek = {
      ...selectedWeek,
      days: selectedWeek.days.map((day) =>
        day.date === date ? { ...day, tasks: update(day.tasks) } : day,
      ),
    };
    onChange(updateWeeklyActionsWeek(state, updatedWeek));
  }

  function addTask(event: FormEvent) {
    event.preventDefault();
    const text = draft.trim();
    if (!text || !selectedDay) return;
    updateDay(selectedDay.date, (tasks) => [
      ...tasks,
      {
        id: makeId("weekly-task"),
        text,
        complete: false,
        createdAt: new Date().toISOString(),
      },
    ]);
    setDraft("");
  }

  function openMeetingNotes() {
    const preferred = customers.find(
      (option) => option.customer === preferredCustomer,
    );
    if (preferred) {
      setMeetingCustomerKey(`${preferred.division}|${preferred.customer}`);
    }
    setMeetingDate(today);
    setMode("meetings");
    setOpen(true);
  }

  function addMeetingNote(event: FormEvent) {
    event.preventDefault();
    const text = meetingDraft.trim();
    const option = customers.find(
      (candidate) =>
        `${candidate.division}|${candidate.customer}` === meetingCustomerKey,
    );
    if (!text || !option) return;
    onMeetingNotesChange([
      ...meetingNotes,
      {
        id: makeId("meeting-note"),
        date: meetingDate,
        division: option.division,
        customer: option.customer,
        text,
        createdAt: new Date().toISOString(),
      },
    ]);
    setMeetingDraft("");
  }

  if (!open) {
    return (
      <div className="notepad-launchers" aria-label="Quick notes">
        <button
          className="weekly-notepad-launcher"
          onClick={() => {
            setMode("weekly");
            setOpen(true);
          }}
        >
          <StickyNote size={19} />
          <span>Weekly Actions</span>
          {openTaskCount > 0 && <b>{openTaskCount}</b>}
        </button>
        <button className="meeting-notes-launcher" onClick={openMeetingNotes}>
          <UserRound size={19} />
          <span>Meeting Notes</span>
        </button>
      </div>
    );
  }

  return (
    <aside
      className={`weekly-notepad ${mode === "meetings" ? "meeting-mode" : ""}`}
      aria-label={mode === "weekly" ? "Weekly Actions" : "Meeting Notes"}
    >
      <header>
        <div>
          <div className="notepad-mode-tabs" role="tablist" aria-label="Quick notes view">
            <button
              className={mode === "weekly" ? "active" : ""}
              onClick={() => setMode("weekly")}
              role="tab"
              aria-selected={mode === "weekly"}
            >
              <StickyNote size={15} /> Weekly Actions
            </button>
            <button
              className={mode === "meetings" ? "active" : ""}
              onClick={() => setMode("meetings")}
              role="tab"
              aria-selected={mode === "meetings"}
            >
              <UserRound size={15} /> Meeting Notes
            </button>
          </div>
          <small>
            {mode === "weekly"
              ? `${dateLabel(selectedWeek.weekStart)} – ${dateLabel(selectedWeek.weekEnd)}`
              : "Daily notes organized by customer"}
          </small>
        </div>
        <div className="weekly-window-actions">
          {mode === "weekly" && (
            <>
              <button
                aria-label="Previous week"
                onClick={() => moveWeek(-1)}
                title="Previous week"
              >
                <ChevronLeft size={18} />
              </button>
              <button
                className="weekly-current-button"
                onClick={returnToCurrentWeek}
                disabled={selectedWeek.weekStart === state.current.weekStart}
              >
                Today
              </button>
              <button
                aria-label="Next week"
                onClick={() => moveWeek(1)}
                title="Next week"
              >
                <ChevronRight size={18} />
              </button>
            </>
          )}
          <button aria-label="Minimize weekly actions" onClick={() => setOpen(false)}>
            <ChevronDown size={18} />
          </button>
        </div>
      </header>
      {mode === "weekly" ? (
      <div className="weekly-notepad-body">
        <div className="notepad-days" role="tablist" aria-label="Work week">
          {selectedWeek.days.map((day) => {
            const parsed = new Date(`${day.date}T12:00:00`);
            const complete = day.tasks.filter((task) => task.complete).length;
            return (
              <button
                className={`${selectedDay?.date === day.date ? "active" : ""} ${day.date === today ? "today" : ""}`}
                key={day.date}
                onClick={() => setSelectedDate(day.date)}
                role="tab"
                aria-selected={selectedDay?.date === day.date}
              >
                <span>
                  {parsed.toLocaleDateString("en-US", { weekday: "long" })}
                </span>
                <strong>
                  {parsed.toLocaleDateString("en-US", {
                    month: "numeric",
                    day: "numeric",
                  })}
                </strong>
                {day.tasks.length > 0 && (
                  <small>
                    {complete}/{day.tasks.length}
                  </small>
                )}
              </button>
            );
          })}
        </div>
        <div className="notepad-tasks">
          <div className="notepad-task-heading">
            <strong>To-do list</strong>
            <small>{selectedDay?.tasks.length ?? 0} items</small>
          </div>
          <div className="notepad-task-list">
            {selectedDay?.tasks.length ? (
              selectedDay.tasks.map((task) => (
                <div className={`notepad-task ${task.complete ? "complete" : ""}`} key={task.id}>
                  <label>
                    <BufferedInput
                      type="checkbox"
                      checked={task.complete}
                      onChange={(event) =>
                        updateDay(selectedDay.date, (tasks) =>
                          tasks.map((item) =>
                            item.id === task.id
                              ? { ...item, complete: event.target.checked }
                              : item,
                          ),
                        )
                      }
                    />
                    <span>{task.text}</span>
                  </label>
                  <button
                    aria-label={`Delete ${task.text}`}
                    onClick={() =>
                      updateDay(selectedDay.date, (tasks) =>
                        tasks.filter((item) => item.id !== task.id),
                      )
                    }
                  >
                    <X size={14} />
                  </button>
                </div>
              ))
            ) : (
              <div className="notepad-empty">
                <CheckCircle2 size={23} />
                <span>No tasks for this day.</span>
              </div>
            )}
          </div>
          <form className="notepad-add" onSubmit={addTask}>
            <BufferedInput
              aria-label="New weekly task"
              value={draft}
              onChange={(event) => setDraft(event.target.value)}
              placeholder="Add a quick note or task…"
            />
            <button aria-label="Add task" disabled={!draft.trim()}>
              <Plus size={17} />
            </button>
          </form>
        </div>
      </div>
      ) : (
        <div className="meeting-notes-body">
          <div className="meeting-notes-toolbar">
            <label>
              <span>Meeting date</span>
              <BufferedInput
                type="date"
                value={meetingDate}
                onChange={(event) => setMeetingDate(event.target.value)}
              />
            </label>
            <button
              className="meeting-today-button"
              onClick={() => setMeetingDate(today)}
              disabled={meetingDate === today}
            >
              Today
            </button>
            <label className="meeting-customer-select">
              <span>Apply notes to customer</span>
              <select
                value={meetingCustomerKey}
                onChange={(event) => setMeetingCustomerKey(event.target.value)}
              >
                {!customers.length && <option value="">No customers available</option>}
                {(["Commercial", "Aerospace"] as Division[]).map((division) => {
                  const divisionCustomers = customers.filter(
                    (option) => option.division === division,
                  );
                  return divisionCustomers.length ? (
                    <optgroup label={division} key={division}>
                      {divisionCustomers.map((option) => (
                        <option
                          key={`${option.division}|${option.customer}`}
                          value={`${option.division}|${option.customer}`}
                        >
                          {option.customer}
                        </option>
                      ))}
                    </optgroup>
                  ) : null;
                })}
              </select>
            </label>
          </div>
          <form className="meeting-note-add" onSubmit={addMeetingNote}>
            <BufferedTextarea
              aria-label="New meeting note"
              value={meetingDraft}
              onChange={(event) => setMeetingDraft(event.target.value)}
              placeholder="Jot down decisions, requests, commitments, or next steps…"
              rows={3}
            />
            <button disabled={!meetingDraft.trim() || !meetingCustomerKey}>
              <Plus size={16} /> Add Meeting Note
            </button>
          </form>
          <div className="meeting-note-heading">
            <strong>{meetingDate === today ? "Today’s notes" : dateLabel(meetingDate)}</strong>
          </div>
          <div className="meeting-note-list">
            {meetingNotesForDate.length ? (
              meetingNotesForDate.map((note) => (
                <article className="meeting-note-card" key={note.id}>
                  <div>
                    <strong>{note.customer}</strong>
                    <small>{note.division}</small>
                  </div>
                  <p>{note.text}</p>
                  <button
                    aria-label={`Delete meeting note for ${note.customer}`}
                    onClick={() =>
                      onMeetingNotesChange(
                        meetingNotes.filter((item) => item.id !== note.id),
                      )
                    }
                  >
                    <Trash2 size={14} />
                  </button>
                </article>
              ))
            ) : (
              <div className="notepad-empty meeting-note-empty">
                <UserRound size={23} />
                <span>No meeting notes for this date.</span>
              </div>
            )}
          </div>
        </div>
      )}
      <footer>
        {mode === "weekly"
          ? "Use the arrows to add or review action notes in past and future weeks."
          : "Meeting notes are saved by date and customer on this computer."}
      </footer>
    </aside>
  );
}

function IntegrationsView({
  onExport,
  onExportBackup,
  onImportBackup,
  onOpenOldData,
  onOpenConfigurations,
  weeklyArchives,
}: {
  onExport: () => void;
  onExportBackup: () => void;
  onImportBackup: (event: ChangeEvent<HTMLInputElement>) => void;
  onOpenOldData: () => void;
  onOpenConfigurations: () => void;
  weeklyArchives: WeeklyWorkWeek[];
}) {
  return (
    <section className="view-stack">
      <div className="view-intro">
        <div>
          <h2>Settings</h2>
          <p>
            Manage local backups, data imports, and weekly history.
          </p>
        </div>
      </div>
      <div className="integration-grid">
        <article className="panel integration-card complete-backup-card">
          <span className="integration-icon excel">
            <FileSpreadsheet />
          </span>
          <div>
            <small>Move everything to another computer</small>
            <h3>Complete backup &amp; restore</h3>
            <p>
              Export all jobs, shortages, notes, tracking, completed
              records, Mechanical Config presets, Project Families,
              Manufacturing organization folders, and Weekly Actions. Import
              the same workbook on another computer to restore the exact saved
              data.
            </p>
          </div>
          <div className="backup-actions">
            <button className="button primary full" onClick={onExportBackup}>
              <Download size={16} /> Export complete backup
            </button>
            <label className="button secondary full backup-import-button">
              <Upload size={16} /> Import complete backup
              <BufferedInput
                type="file"
                accept=".xlsx"
                onChange={onImportBackup}
                aria-label="Import complete Excel backup"
              />
            </label>
          </div>
          <p className="backup-warning">
            Import asks for confirmation before replacing data on this computer.
          </p>
        </article>
        <article className="panel integration-card legacy-booking-card">
          <span className="integration-icon old-data">
            <FolderKanban />
          </span>
          <div>
            <small>Multiple jobs · review required</small>
            <h3>OLD DATA Production Booking</h3>
            <p>
              Upload an old Excel register or screenshot. Every row becomes a
              separate job review page, and no job is booked until you confirm
              it.
            </p>
          </div>
          <button className="button primary full" onClick={onOpenOldData}>
            <Upload size={16} /> New Project Entry
          </button>
        </article>
        <article className="panel integration-card mechanical-preset-card">
          <span className="integration-icon old-data">
            <Settings2 />
          </span>
          <div>
            <small>CCA and LRU quick booking</small>
            <h3>Preset Mechanical Configs</h3>
            <p>
              Save KSID-linked CCA and LRU configurations. Applying a preset to
              New Project fills the business section, customer folder, PN Name,
              PN#, Rev, contact, assembly settings, and configured quantities
              while leaving Job#, PO#, and Quote# for manual entry.
            </p>
          </div>
          <button
            className="button primary full"
            onClick={onOpenConfigurations}
          >
            <Settings2 size={16} /> Manage Mechanical Configs
          </button>
        </article>
        <article className="panel integration-card weekly-actions-card">
          <span className="integration-icon weekly-actions-icon">
            <CheckCircle2 />
          </span>
          <div>
            <small>Past and future weeks</small>
            <h3>Weekly Actions</h3>
            <p>
              Monday–Friday entries are saved locally and remain available when
              you move between weeks.
            </p>
          </div>
          <div className="weekly-archive-list">
            {weeklyArchives.length ? (
              weeklyArchives.map((week) => (
                <details key={week.weekStart}>
                  <summary>
                    <span>
                      {dateLabel(week.weekStart)} – {dateLabel(week.weekEnd)}
                    </span>
                    <b>
                      {week.days.reduce((total, day) => total + day.tasks.length, 0)}
                    </b>
                  </summary>
                  <div className="weekly-archive-days">
                    {week.days.map((day) => (
                      <section key={day.date}>
                        <strong>
                          {new Date(`${day.date}T12:00:00`).toLocaleDateString(
                            "en-US",
                            { weekday: "long", month: "numeric", day: "numeric" },
                          )}
                        </strong>
                        {day.tasks.length ? (
                          day.tasks.map((task) => (
                            <p className={task.complete ? "complete" : ""} key={task.id}>
                              {task.complete ? "✓" : "○"} {task.text}
                            </p>
                          ))
                        ) : (
                          <p className="empty-day">No actions</p>
                        )}
                      </section>
                    ))}
                  </div>
                </details>
              ))
            ) : (
              <div className="weekly-archive-empty">
                Your first completed week will appear here.
              </div>
            )}
          </div>
        </article>
        <article className="panel integration-card">
          <span className="integration-icon excel">
            <FileSpreadsheet />
          </span>
          <div>
            <small>Job register</small>
            <h3>Job export</h3>
            <p>
              Download all commercial and aerospace job fields as a formatted
              .xlsx workbook.
            </p>
          </div>
          <button className="button primary full" onClick={onExport}>
            <Download size={16} /> Export jobs
          </button>
        </article>
        <article className="panel integration-card">
          <span className="integration-icon excel">
            <Upload />
          </span>
          <div>
            <small>Shortage lists</small>
            <h3>Excel and screenshot upload</h3>
            <p>
              Upload .xlsx, .xls, .csv, or a clear shortage-table screenshot.
              PCB rows and green received rows are ignored; Customer Supplied
              rows are checked automatically.
            </p>
          </div>
        </article>
      </div>
      <div className="privacy-note">
        <Settings2 size={18} />
        <span>
          <strong>Business-day schedule:</strong> calculated dates skip weekends,
          the listed U.S. holidays, and Christmas Eve. Krypton Dock starts from
          the later of PCB availability and the longest shortage lead time, then
          adds assembly and selected special-process turn times.
        </span>
      </div>
    </section>
  );
}

function AssemblyConfigurationsView({
  recipes,
  onChange,
  ksidProfiles,
  customersByDivision,
  onBack,
  notify,
}: {
  recipes: AssemblyRecipe[];
  onChange: (recipes: AssemblyRecipe[]) => void;
  ksidProfiles: KsidProfile[];
  customersByDivision: Record<Division, string[]>;
  onBack: () => void;
  notify: (message: string) => void;
}) {
  const [editingId, setEditingId] = useState<string | null>(null);
  const [name, setName] = useState("");
  const [outputLevel, setOutputLevel] =
    useState<AssemblyRecipe["outputLevel"]>("CCA");
  const [outputKsid, setOutputKsid] = useState("");
  const [division, setDivision] = useState<Division>("Commercial");
  const [customer, setCustomer] = useState("");
  const [pnName, setPnName] = useState("");
  const [outputPn, setOutputPn] = useState("");
  const [outputRev, setOutputRev] = useState("");
  const [contact, setContact] = useState("");
  const [assemblyTurnDays, setAssemblyTurnDays] = useState(
    defaultMechanicalAssemblyDays("CCA"),
  );
  const [requirements, setRequirements] = useState<AssemblyRequirement[]>([
    {
      id: makeId("requirement"),
      inputLevel: "PCBA",
      ksid: "",
      pnName: "",
      pn: "",
      rev: "",
      quantityPerAssembly: 1,
    },
  ]);
  const customerSuggestions = useMemo(
    () =>
      [
        ...new Set(
          [
            ...customersByDivision[division],
            ...ksidProfiles
            .filter((profile) => profile.division === division)
            .map((profile) => profile.customer.trim()),
          ]
            .filter(Boolean),
        ),
      ].sort((a, b) => a.localeCompare(b)),
    [customersByDivision, division, ksidProfiles],
  );

  function clearForm(level: AssemblyRecipe["outputLevel"] = outputLevel) {
    setEditingId(null);
    setName("");
    setOutputKsid("");
    setDivision("Commercial");
    setCustomer("");
    setPnName("");
    setOutputPn("");
    setOutputRev("");
    setContact("");
    setAssemblyTurnDays(defaultMechanicalAssemblyDays(level));
    setRequirements([
      {
        id: makeId("requirement"),
        inputLevel: level === "CCA" ? "PCBA" : "CCA",
        ksid: "",
        pnName: "",
        pn: "",
        rev: "",
        quantityPerAssembly: 1,
      },
    ]);
  }

  function changeLevel(level: AssemblyRecipe["outputLevel"]) {
    setOutputLevel(level);
    setAssemblyTurnDays(defaultMechanicalAssemblyDays(level));
    setRequirements((current) =>
      current.map((item) => ({
        ...item,
        inputLevel: level === "CCA" ? "PCBA" : "CCA",
      })),
    );
  }

  function updateRequirement(
    id: string,
    change: Partial<AssemblyRequirement>,
  ) {
    setRequirements((current) =>
      current.map((item) => (item.id === id ? { ...item, ...change } : item)),
    );
  }

  function updateRequirementKsid(id: string, value: string) {
    if (!value.trim()) {
      updateRequirement(id, { ksid: "", pnName: "", pn: "", rev: "" });
      return;
    }
    const profile = ksidProfileFor(value, ksidProfiles);
    const savedComponent = recipes.find(
      (recipe) =>
        normalizeKsid(recipe.outputKsid) === normalizeKsid(value),
    );
    updateRequirement(id, {
      ksid: value,
      ...(profile || savedComponent
        ? {
            pnName: profile?.pnName || savedComponent?.pnName || "",
            pn: profile?.pn || savedComponent?.outputPn || "",
            rev: profile?.rev || savedComponent?.outputRev || "",
          }
        : {}),
    });
    if (profile || savedComponent) {
      notify(
        `KSID matched. ${
          profile?.pnName ||
          savedComponent?.pnName ||
          profile?.pn ||
          savedComponent?.outputPn
        } was filled into the required component and remains editable.`,
      );
    }
  }

  function updateOutputKsid(value: string) {
    setOutputKsid(value);
    if (!value.trim()) {
      setCustomer("");
      setPnName("");
      setOutputPn("");
      setOutputRev("");
      setContact("");
      return;
    }
    const profile = ksidProfileFor(value, ksidProfiles);
    if (!profile) return;
    setDivision(profile.division);
    setCustomer(profile.customer);
    setPnName(profile.pnName);
    setOutputPn(profile.pn);
    setOutputRev(profile.rev);
    setContact(profile.contact);
    notify(
      "KSID matched. The preset output and most recent customer folder were filled in and remain editable.",
    );
  }

  function save(event: FormEvent) {
    event.preventDefault();
    const cleanRequirements = requirements
      .filter((item) => item.pn.trim())
      .map((item) => ({
        ...item,
        inputLevel:
          outputLevel === "CCA" ? ("PCBA" as const) : item.inputLevel,
        ksid: item.ksid.trim(),
        pnName: item.pnName.trim(),
        pn: item.pn.trim(),
        rev: item.rev.trim(),
        quantityPerAssembly: Math.max(1, Number(item.quantityPerAssembly) || 1),
      }));
    if (
      !name.trim() ||
      !outputKsid.trim() ||
      !customer.trim() ||
      !pnName.trim() ||
      !outputPn.trim() ||
      !cleanRequirements.length
    ) {
      notify(
        "Enter a preset name, output KSID, customer folder, PN Name, output PN, and at least one required input PN.",
      );
      return;
    }
    const recipe: AssemblyRecipe = {
      id: editingId ?? makeId("assembly-recipe"),
      name: name.trim(),
      outputLevel,
      outputKsid: outputKsid.trim(),
      division,
      customer: customer.trim(),
      pnName: pnName.trim(),
      outputPn: outputPn.trim(),
      outputRev: outputRev.trim(),
      contact: contact.trim(),
      assemblyTurnDays,
      requirements: cleanRequirements,
      createdAt:
        recipes.find((item) => item.id === editingId)?.createdAt ??
        new Date().toISOString(),
    };
    onChange(
      editingId
        ? recipes.map((item) => (item.id === editingId ? recipe : item))
        : [recipe, ...recipes],
    );
    notify(`${outputLevel} configuration saved.`);
    clearForm(outputLevel);
  }

  function edit(recipe: AssemblyRecipe) {
    setEditingId(recipe.id);
    setName(recipe.name);
    setOutputLevel(recipe.outputLevel);
    setOutputKsid(recipe.outputKsid);
    setDivision(recipe.division);
    setCustomer(recipe.customer);
    setPnName(recipe.pnName);
    setOutputPn(recipe.outputPn);
    setOutputRev(recipe.outputRev);
    setContact(recipe.contact);
    setAssemblyTurnDays(recipe.assemblyTurnDays);
    setRequirements(recipe.requirements.map((item) => ({ ...item })));
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  return (
    <section className="view-stack assembly-config-view">
      <div className="view-intro">
        <div>
          <h2>Preset Mechanical Configs</h2>
          <p>
            Define how many PCBAs make one CCA and how many CCAs make one LRU.
            Each preset also stores the KSID-linked booking details used by New Project.
          </p>
        </div>
        <button className="button secondary" onClick={onBack}>
          <ChevronLeft size={16} /> Back to Settings
        </button>
      </div>
      <form className="panel assembly-config-form" onSubmit={save}>
        <div className="assembly-config-heading">
          <div>
            <p className="section-kicker">Many-to-one build preset</p>
            <h3>{editingId ? "Edit preset" : "New preset"}</h3>
          </div>
          {editingId && (
            <button type="button" className="button ghost small" onClick={() => clearForm(outputLevel)}>
              Cancel edit
            </button>
          )}
        </div>
        <div className="assembly-level-picker">
          {(["CCA", "LRU"] as AssemblyRecipe["outputLevel"][]).map((level) => (
            <label className={outputLevel === level ? "selected" : ""} key={level}>
              <BufferedInput
                type="radio"
                checked={outputLevel === level}
                onChange={() => changeLevel(level)}
              />
              <strong>{level} configuration</strong>
              <small>
                {level === "CCA" ? "PCBAs feed this CCA" : "CCAs feed this LRU"}
              </small>
            </label>
          ))}
        </div>
        <div className="assembly-preset-details">
          <label>
            Output KSID
            <BufferedInput
              value={outputKsid}
              onChange={(event) => setOutputKsid(event.target.value)}
              onBlur={() => updateOutputKsid(outputKsid)}
              placeholder="Enter KSID to auto-fill"
            />
          </label>
          <label>
            Business Section
            <select
              value={division}
              onChange={(event) =>
                setDivision(event.target.value as Division)
              }
            >
              <option>Commercial</option>
              <option>Aerospace</option>
            </select>
          </label>
          <label>
            Customer Sub-Category / Folder
            <BufferedInput
              list={`mechanical-customer-options-${division.toLowerCase()}`}
              value={customer}
              onChange={(event) => setCustomer(event.target.value)}
              placeholder="Search an existing folder or type a new customer"
            />
            <datalist
              id={`mechanical-customer-options-${division.toLowerCase()}`}
            >
              {customerSuggestions.map((item) => (
                <option key={item} value={item} />
              ))}
            </datalist>
          </label>
          <label>
            PN Name
            <BufferedInput
              value={pnName}
              onChange={(event) => setPnName(event.target.value)}
            />
          </label>
          <label>
            Contact
            <BufferedInput
              value={contact}
              onChange={(event) => setContact(event.target.value)}
            />
          </label>
          <label>
            Mechanical Assembly Turn Time
            <BufferedInput
              type="number"
              min="0"
              value={assemblyTurnDays}
              onChange={(event) =>
                setAssemblyTurnDays(
                  Math.max(0, Number(event.target.value) || 0),
                )
              }
            />
          </label>
        </div>
        <div className="assembly-output-grid">
          <label>
            Configuration Name
            <BufferedInput value={name} onChange={(event) => setName(event.target.value)} placeholder="Example: HVDU LRU" />
          </label>
          <label>
            Output {outputLevel} PN#
            <BufferedInput value={outputPn} onChange={(event) => setOutputPn(event.target.value)} placeholder="Finished assembly PN" />
          </label>
          <label>
            Output Rev <span>(optional)</span>
            <BufferedInput value={outputRev} onChange={(event) => setOutputRev(event.target.value)} />
          </label>
        </div>
        <div className="assembly-requirements-editor">
          <div className="assembly-requirements-title">
            <div>
              <strong>
                Required {outputLevel === "CCA" ? "PCBAs" : "CCAs / PCBAs"}
              </strong>
              <small>Quantity is required for one finished {outputLevel}.</small>
            </div>
            <button
              type="button"
              className="button secondary small"
              onClick={() =>
                setRequirements((current) => [
                  ...current,
                  {
                    id: makeId("requirement"),
                    inputLevel: outputLevel === "CCA" ? "PCBA" : "CCA",
                    ksid: "",
                    pnName: "",
                    pn: "",
                    rev: "",
                    quantityPerAssembly: 1,
                  },
                ])
              }
            >
              <Plus size={15} /> Add different PN
            </button>
          </div>
          <div className="assembly-requirement-head">
            <span>Input level</span><span>Required KSID</span><span>PN Name</span><span>Required PN#</span><span>Rev</span><span>QTY per {outputLevel}</span><span />
          </div>
          {requirements.map((requirement) => (
            <div className="assembly-requirement-row" key={requirement.id}>
              {outputLevel === "LRU" ? (
                <select
                  value={requirement.inputLevel}
                  onChange={(event) =>
                    updateRequirement(requirement.id, {
                      inputLevel: event.target.value as "CCA" | "PCBA",
                    })
                  }
                  aria-label="Required input level"
                >
                  <option value="CCA">CCA</option>
                  <option value="PCBA">PCBA</option>
                </select>
              ) : (
                <strong>PCBA</strong>
              )}
              <BufferedInput
                value={requirement.ksid}
                onChange={(event) =>
                  updateRequirement(requirement.id, { ksid: event.target.value })
                }
                onBlur={() =>
                  updateRequirementKsid(requirement.id, requirement.ksid)
                }
                placeholder="KSID"
              />
              <BufferedInput
                value={requirement.pnName}
                onChange={(event) =>
                  updateRequirement(requirement.id, {
                    pnName: event.target.value,
                  })
                }
                placeholder="Component name"
              />
              <BufferedInput value={requirement.pn} onChange={(event) => updateRequirement(requirement.id, { pn: event.target.value })} placeholder="Part number" />
              <BufferedInput value={requirement.rev} onChange={(event) => updateRequirement(requirement.id, { rev: event.target.value })} placeholder="Any" />
              <BufferedInput className={requirement.quantityPerAssembly === "" ? "missing-input" : ""} type="text" inputMode="numeric" value={requirement.quantityPerAssembly} onChange={(event) => updateRequirement(requirement.id, { quantityPerAssembly: event.target.value === "" ? "" : Math.max(1, Number(event.target.value) || 1) })} />
              <button type="button" className="icon-button" aria-label="Remove requirement" disabled={requirements.length === 1} onClick={() => setRequirements((current) => current.filter((item) => item.id !== requirement.id))}>
                <Trash2 size={16} />
              </button>
            </div>
          ))}
        </div>
        <div className="modal-actions">
          <button className="button primary"><Check size={16} /> Save preset</button>
        </div>
      </form>
      <div className="assembly-config-list">
        {recipes.map((recipe) => (
          <article className="panel assembly-recipe-card" key={recipe.id}>
            <header>
              <span className={`build-level-badge ${recipe.outputLevel.toLowerCase()}`}>{recipe.outputLevel}</span>
              <div>
                <h3>{recipe.name}</h3>
                <p>
                  KSID {recipe.outputKsid || "—"} · {recipe.division} / {recipe.customer || "Unassigned"} · Output: {recipe.outputPn}{recipe.outputRev ? ` Rev ${recipe.outputRev}` : ""}
                </p>
              </div>
              <div className="assembly-recipe-actions">
                <button className="button secondary small" onClick={() => edit(recipe)}>Edit</button>
                <button className="icon-button" aria-label={`Delete ${recipe.name}`} onClick={() => {
                  if (!window.confirm(`Delete the ${recipe.name} preset? Existing jobs will keep their saved input requirements.`)) return;
                  onChange(recipes.filter((item) => item.id !== recipe.id));
                  notify("Mechanical preset deleted.");
                }}><Trash2 size={16} /></button>
              </div>
            </header>
            <div className="recipe-flow">
              {recipe.requirements.map((requirement) => (
                <span key={requirement.id}>
                  <b>{requirement.quantityPerAssembly}×</b> {requirement.inputLevel} {requirement.pn}{requirement.rev ? ` Rev ${requirement.rev}` : ""}
                </span>
              ))}
              <ChevronRight size={18} />
              <strong>1× {recipe.outputLevel} {recipe.outputPn}</strong>
            </div>
          </article>
        ))}
        {!recipes.length && (
          <div className="panel empty-table">No assembly configurations saved yet.</div>
        )}
      </div>
    </section>
  );
}

/* Previous project form retained here for migration reference.
function NewJobModal({
  onClose,
  onCreate,
  recipes,
  jobs,
  ksidProfiles,
}: {
  onClose: () => void;
  onCreate: (job: Job | Job[]) => void;
  recipes: AssemblyRecipe[];
  jobs: Job[];
  ksidProfiles: KsidProfile[];
}) {
  const [division, setDivision] = useState<Division>("Commercial");
  const [polymerics, setPolymerics] = useState(false);
  const [externalTesting, setExternalTesting] = useState(false);
  const [selectedPoly, setSelectedPoly] = useState<PolymericsOption[]>([]);
  function submit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const data = new FormData(event.currentTarget);
    const createdDate = String(data.get("createdDate"));
    const noteText = String(data.get("initialNote") || "").trim();
    onCreate({
      id: makeId("job"),
      division,
      customer: String(data.get("customer")),
      jobNumber: String(data.get("jobNumber")),
      ksid: String(data.get("ksid")),
      pnName: String(data.get("pnName")),
      rev: String(data.get("rev")),
      projectType: String(data.get("projectType")) as ProjectType,
      contact: String(data.get("contact")),
      dueDate: String(data.get("dueDate")),
      poNumber: String(data.get("poNumber")),
      quoteNumber: String(data.get("quoteNumber")),
      status: String(data.get("status")) as JobStatus,
      specialProcesses: [
        polymerics ? "Polymerics" : "",
        externalTesting ? "External Testing" : "",
      ].filter(Boolean),
      polymericsOptions: selectedPoly,
      createdDate,
      confirmedDate: String(data.get("confirmedDate") || ""),
      allPartsReceivedDate: "",
      smtDays: Number(data.get("smtDays") || 1),
      shortages: [],
      notes: noteText
        ? [
            {
              id: makeId("note"),
              date: createdDate,
              createdAt: new Date().toISOString(),
              text: noteText,
            },
          ]
        : [],
    });
  }
  return (
    <div
      className="modal-layer"
      onMouseDown={(event) => event.target === event.currentTarget && onClose()}
    >
      <form className="modal-card new-job-modal" onSubmit={submit}>
        <div className="modal-header">
          <div>
            <p className="section-kicker">Production booking</p>
            <h2>New project</h2>
            <p>
              Create the job, customer folder, manufacturing status, and
              workflow timelines.
            </p>
          </div>
          <button
            type="button"
            className="icon-button"
            aria-label="Close"
            onClick={onClose}
          >
            <X />
          </button>
        </div>
        <fieldset className="division-picker">
          <legend>Business section</legend>
          {(["Commercial", "Aerospace"] as Division[]).map((item) => (
            <label key={item} className={division === item ? "selected" : ""}>
              <BufferedInput
                type="radio"
                checked={division === item}
                onChange={() => setDivision(item)}
              />
              <span className={`division-icon ${item.toLowerCase()}`}>
                {item === "Commercial" ? <Factory /> : <Gauge />}
              </span>
              <span>
                <strong>{item}</strong>
                <small>Creates the job in the {item} section</small>
              </span>
            </label>
          ))}
        </fieldset>
        <div className="job-form-grid">
          <label className="wide">
            Customer Sub-Category / Folder
            <BufferedInput name="customer" required placeholder="Example: Fujitsu" />
          </label>
          <label>
            Job #<BufferedInput name="jobNumber" required />
          </label>
          <label>
            KSID
            <BufferedInput name="ksid" required />
          </label>
          <label className="wide">
            PN Name
            <BufferedInput
              name="pnName"
              required
              placeholder="Part number and description"
            />
          </label>
          <label>
            Rev
            <BufferedInput name="rev" required />
          </label>
          <label>
            Project Type
            <select name="projectType">
              {projectTypes.map((item) => (
                <option key={item}>{item}</option>
              ))}
            </select>
          </label>
          <label>
            Contact
            <BufferedInput name="contact" required />
          </label>
          <label>
            Due Date
            <BufferedInput name="dueDate" type="date" required />
          </label>
          <label>
            PO#
            <BufferedInput name="poNumber" />
          </label>
          <label>
            Quote#
            <BufferedInput name="quoteNumber" />
          </label>
          <label>
            Status
            <select name="status">
              {jobStatuses.map((item) => (
                <option key={item}>{item}</option>
              ))}
            </select>
          </label>
          <label>
            Project Creation Date
            <BufferedInput
              name="createdDate"
              type="date"
              defaultValue={chicagoDateKey()}
              required
            />
          </label>
          <label>
            Project Confirmation Date
            <BufferedInput name="confirmedDate" type="date" />
          </label>
          <label>
            SMT Process Turn Time
            <select name="smtDays" defaultValue="2">
              {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((day) => (
                <option key={day} value={day}>
                  {day} day{day === 1 ? "" : "s"}
                </option>
              ))}
            </select>
          </label>
        </div>
        <fieldset className="process-picker">
          <legend>Special Processes</legend>
          <label>
            <BufferedInput
              type="checkbox"
              checked={polymerics}
              onChange={(event) => setPolymerics(event.target.checked)}
            />{" "}
            Polymerics
          </label>
          <label>
            <BufferedInput
              type="checkbox"
              checked={externalTesting}
              onChange={(event) => setExternalTesting(event.target.checked)}
            />{" "}
            External Testing
          </label>
          <label>
            <BufferedInput
              type="checkbox"
              checked={faiReport}
              onChange={(event) => setFaiReport(event.target.checked)}
            />{" "}
            FAI Report
          </label>
          <label>
            <BufferedInput
              type="checkbox"
              checked={otherProcess}
              onChange={(event) => {
                setOtherProcess(event.target.checked);
                if (!event.target.checked)
                  setMissingFields((current) => {
                    const next = new Set(current);
                    next.delete("otherSpecialProcess");
                    next.delete("otherSpecialProcessTurnDays");
                    return next;
                  });
              }}
            />{" "}
            Others
          </label>
          {polymerics && (
            <div className="polymerics-options">
              <span>Polymerics options</span>
              {polymericsOptions.map((item) => (
                <label key={item}>
                  <BufferedInput
                    type="checkbox"
                    checked={selectedPoly.includes(item)}
                    onChange={(event) =>
                      setSelectedPoly((current) =>
                        event.target.checked
                          ? [...current, item]
                          : current.filter((value) => value !== item),
                      )
                    }
                  />{" "}
                  {item}
                </label>
              ))}
            </div>
          )}
        </fieldset>
        <label className="initial-note">
          Initial dated note <span>(optional)</span>
          <BufferedTextarea
            name="initialNote"
            rows={3}
            placeholder="Add the first booking update…"
          />
        </label>
        <div className="timeline-preview">
          <CalendarClock size={18} />
          <span>
            <strong>Automatic target dates</strong>
            <small>
              Shortage list: +3 days · Fabrication dock: +3 days from
              confirmation · Kitting: +1 day after all parts received · SMT:
              selected duration
            </small>
          </span>
        </div>
        <div className="modal-actions">
          <button type="button" className="button ghost" onClick={onClose}>
            Cancel
          </button>
          <button className="button primary">
            <Plus size={16} /> Create job
          </button>
        </div>
      </form>
    </div>
  );
}
*/

type JobDraft = {
  customer: string;
  jobNumber: string;
  ksid: string;
  pnName: string;
  pn: string;
  rev: string;
  quantity: string;
  projectType: "" | ProjectType;
  contact: string;
  customerDueDate: string;
  poNumber: string;
  quoteNumber: string;
  status: "" | JobStatus;
  createdDate: string;
  fabricationTurnDays: string;
  assemblyTurnDays: string;
  polymericsTurnDays: string;
  externalTestingTurnDays: string;
  smtDays: string;
  otherSpecialProcess: string;
  otherSpecialProcessTurnDays: string;
  faiReportTurnDays?: string;
  initialNote: string;
};

type LinkedBuildDraft = {
  id: string;
  level: BuildLevel;
  recipeId: string;
  quantityMultiplier: number;
  fields: JobDraft;
};

type LegacyImportRow = {
  id: string;
  sourceRow: number;
  division: "" | Division;
  buildLevel: BuildLevel;
  familyName: string;
  linkedJobIds: string[];
  fields: JobDraft;
  booked: boolean;
};

const requiredDraftFields: (keyof JobDraft)[] = [
  "customer",
  "jobNumber",
  "ksid",
  "pnName",
  "pn",
  "rev",
  "quantity",
  "projectType",
  "contact",
  "status",
  "createdDate",
  "fabricationTurnDays",
  "assemblyTurnDays",
  "smtDays",
];

const legacyFieldLabels: Partial<Record<keyof JobDraft, string>> = {
  customer: "Customer folder",
  jobNumber: "Job #",
  ksid: "KSID",
  pnName: "PN Name",
  pn: "PN",
  rev: "Rev",
  quantity: "QTY",
  projectType: "Project Type",
  contact: "Contact",
  status: "Status",
  createdDate: "Project Creation Date",
  fabricationTurnDays: "Fabrication Turn Time",
  assemblyTurnDays: "Assembly Turn Time",
  smtDays: "SMT Turn Time",
};

function emptyLegacyDraft(): JobDraft {
  return {
    customer: "",
    jobNumber: "",
    ksid: "",
    pnName: "",
    pn: "",
    rev: "",
    quantity: "",
    projectType: "",
    contact: "",
    customerDueDate: "",
    poNumber: "",
    quoteNumber: "",
    status: "",
    createdDate: "",
    fabricationTurnDays: "",
    assemblyTurnDays: "",
    polymericsTurnDays: "",
    externalTestingTurnDays: "",
    smtDays: "",
    otherSpecialProcess: "",
    otherSpecialProcessTurnDays: "",
    initialNote: "",
  };
}

function linkedBuildDraft(level: BuildLevel, inherited: JobDraft): LinkedBuildDraft {
  return {
    id: makeId(`${level.toLowerCase()}-draft`),
    level,
    recipeId: "",
    quantityMultiplier: 1,
    fields: {
      ...emptyLegacyDraft(),
      customer: inherited.customer,
      projectType: level === "PCBA" ? "New" : "Assembly Only",
      contact: inherited.contact,
      customerDueDate: inherited.customerDueDate,
      poNumber: inherited.poNumber,
      quoteNumber: inherited.quoteNumber,
      status:
        level === "PCBA"
          ? "Waiting on Parts"
          : level === "CCA"
            ? "Waiting for PCBAs"
            : "Waiting for CCAs",
      createdDate: inherited.createdDate || chicagoDateKey(),
      fabricationTurnDays: level === "PCBA" ? "0" : "0",
      assemblyTurnDays: inherited.assemblyTurnDays || "1",
      smtDays: level === "PCBA" ? inherited.smtDays || "2" : "1",
    },
  };
}

function defaultMechanicalAssemblyDays(level: Exclude<BuildLevel, "PCBA">) {
  return level === "CCA" ? 5 : 2;
}

function cleanImportedCell(value: unknown) {
  return String(value ?? "")
    .trim()
    .replace(/^[‘’“”'"|`]+/, "")
    .replace(/[‘’“”'"|`]+$/, "");
}

function cleanImportedKsid(value: unknown) {
  const withoutLabel = cleanImportedCell(value)
    .replace(/^\s*KSID\s*(?:#|No\.?)?\s*[:=\-]?\s*/i, "")
    .replace(/^\s*#+\s*/, "");
  const compact = withoutLabel.replace(/\s+/g, "");
  return compact.match(/[A-Z0-9][A-Z0-9-]*/i)?.[0] ?? "";
}

function matchingProjectType(value: unknown): "" | ProjectType {
  const normalized = normalizeHeading(cleanImportedCell(value));
  return (
    projectTypes.find((item) => normalizeHeading(item) === normalized) ?? ""
  );
}

function matchingJobStatus(value: unknown): "" | JobStatus {
  const normalized = normalizeHeading(cleanImportedCell(value));
  if (normalized === normalizeHeading("Waiting for PCBA")) return "Waiting for PCBAs";
  return jobStatuses.find((item) => normalizeHeading(item) === normalized) ?? "";
}

function legacyRowFromRecord(
  record: Record<string, unknown>,
  sourceRow: number,
): LegacyImportRow | null {
  const row = Object.fromEntries(
    Object.entries(record).map(([key, value]) => [normalizeHeading(key), value]),
  );
  const value = (...keys: string[]) =>
    keys
      .map((key) => row[normalizeHeading(key)])
      .find((item) => item !== undefined && cleanImportedCell(item)) ?? "";
  const divisionValue = cleanImportedCell(value("Division", "Business Section"));
  const fields: JobDraft = {
    ...emptyLegacyDraft(),
    customer: cleanImportedCell(
      value(
        "Customer Sub-Category / Folder",
        "Customer Sub-Category",
        "Customer Folder",
        "Customer",
        "Customer Name",
      ),
    ),
    jobNumber: cleanImportedCell(value("Job #", "Job Number", "Job No")),
    ksid: cleanImportedKsid(value("KSID")),
    pnName: cleanImportedCell(value("PN Name", "Part Name", "Job Name")),
    pn: cleanImportedCell(value("PN", "PN#", "Part Number", "Part #")),
    rev: cleanImportedCell(value("REV", "Rev", "Revision")),
    quantity: cleanImportedCell(value("QTY", "Quantity")),
    projectType: matchingProjectType(
      value("Project Type", "Type", "Job Type", "Job Types"),
    ),
    contact: cleanImportedCell(value("Contact", "POC", "Point of Contact")),
    customerDueDate: normalizeUploadedDate(
      value("Customer Due Date", "Due Date"),
    ),
    poNumber: cleanImportedCell(value("PO#", "PO Number", "PO")),
    quoteNumber: cleanImportedCell(
      value("Quote#", "Quote Number", "Quote"),
    ),
    status:
      matchingJobStatus(value("Status")) || "Waiting on Parts",
    createdDate:
      normalizeUploadedDate(
        value("Project Creation Date", "Creation Date", "Booked Date"),
      ) || chicagoDateKey(),
    fabricationTurnDays:
      cleanImportedCell(value("Fabrication Turn Time", "Fab Turn Time")).match(
        /\d+/,
      )?.[0] ?? "",
    assemblyTurnDays:
      cleanImportedCell(value("Assembly Turn Time")).match(/\d+/)?.[0] ?? "",
    smtDays:
      cleanImportedCell(value("SMT Turn Time", "SMT Days")).match(/\d+/)?.[0] ??
      "",
    initialNote: cleanImportedCell(value("Initial Note", "Notes", "Note")),
  };
  if (
    ![
      fields.customer,
      fields.jobNumber,
      fields.ksid,
      fields.pn,
      fields.rev,
      fields.quantity,
      fields.projectType,
      fields.customerDueDate,
    ].some(Boolean)
  ) {
    return null;
  }
  return {
    id: makeId("legacy-row"),
    sourceRow,
    division: /aerospace/i.test(divisionValue)
      ? "Aerospace"
      : /commercial/i.test(divisionValue)
        ? "Commercial"
        : "",
    buildLevel: fields.jobNumber.trim().startsWith("5") ? "CCA" : "PCBA",
    familyName: "",
    linkedJobIds: [],
    fields,
    booked: false,
  };
}

function oldBookingPriority(jobNumber: string) {
  const trimmed = jobNumber.trim();
  if (trimmed.startsWith("1")) return 0;
  if (trimmed.startsWith("5")) return 2;
  return 1;
}

function sortLegacyBookingRows(rows: LegacyImportRow[]) {
  return [...rows].sort(
    (a, b) =>
      oldBookingPriority(a.fields.jobNumber) -
        oldBookingPriority(b.fields.jobNumber) ||
      a.fields.jobNumber.localeCompare(b.fields.jobNumber, undefined, {
        numeric: true,
      }) ||
      a.sourceRow - b.sourceRow,
  );
}

function legacyMissingFields(row: LegacyImportRow) {
  return requiredDraftFields.filter(
    (key) => !cleanImportedCell(row.fields[key]),
  );
}

type OcrWord = {
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
};

type BookingOcrZone =
  | "jobMatchId"
  | "division"
  | "jobNumberId"
  | "ksid"
  | "customer"
  | "contact"
  | "projectType"
  | "quantity"
  | "projectName"
  | "projectPartNumber"
  | "rev"
  | "poNumber"
  | "quoteNumber"
  | "customerDueDate"
  | "fabricationTurnDays"
  | "assemblyTurnDays";

type BookingOcrZones = Partial<Record<BookingOcrZone, string>>;

const bookingOcrZoneDefinitions: Array<{
  field: BookingOcrZone;
  left: number;
  right: number;
  top: number;
  bottom: number;
  whitelist?: string;
}> = [
  { field: "jobMatchId", left: 0.913, right: 0.998, top: 0, bottom: 0.079, whitelist: "0123456789" },
  { field: "division", left: 0.38, right: 0.79, top: 0, bottom: 0.079 },
  { field: "jobNumberId", left: 0.008, right: 0.079, top: 0.209, bottom: 0.258, whitelist: "0123456789" },
  { field: "ksid", left: 0.008, right: 0.098, top: 0.337, bottom: 0.386, whitelist: "0123456789" },
  { field: "customer", left: 0.11, right: 0.317, top: 0.337, bottom: 0.386 },
  { field: "contact", left: 0.331, right: 0.55, top: 0.337, bottom: 0.386 },
  { field: "projectType", left: 0.801, right: 0.985, top: 0.309, bottom: 0.382 },
  { field: "quantity", left: 0.008, right: 0.098, top: 0.45, bottom: 0.499, whitelist: "0123456789" },
  { field: "projectName", left: 0.331, right: 0.55, top: 0.45, bottom: 0.499 },
  { field: "projectPartNumber", left: 0.557, right: 0.714, top: 0.45, bottom: 0.499 },
  { field: "rev", left: 0.723, right: 0.773, top: 0.45, bottom: 0.499, whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.-" },
  { field: "poNumber", left: 0.01, right: 0.112, top: 0.684, bottom: 0.722, whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._/" },
  { field: "quoteNumber", left: 0.119, right: 0.168, top: 0.684, bottom: 0.722, whitelist: "0123456789" },
  { field: "customerDueDate", left: 0.802, right: 0.985, top: 0.684, bottom: 0.755, whitelist: "0123456789/:AMPamp " },
  { field: "fabricationTurnDays", left: 0.802, right: 0.895, top: 0.928, bottom: 0.995, whitelist: "0123456789" },
  { field: "assemblyTurnDays", left: 0.898, right: 0.995, top: 0.928, bottom: 0.995, whitelist: "0123456789" },
];

function wordsFromTsv(tsv: string) {
  return tsv
    .split(/\r?\n/)
    .slice(1)
    .map((line) => {
      const cells = line.split("\t");
      if (cells[0] !== "5" || !cells.slice(11).join("\t").trim()) return null;
      return {
        text: cleanImportedCell(cells.slice(11).join("\t")),
        left: Number(cells[6]),
        top: Number(cells[7]),
        width: Number(cells[8]),
        height: Number(cells[9]),
      } satisfies OcrWord;
    })
    .filter((word): word is OcrWord => Boolean(word));
}

function ocrPageSize(tsv: string) {
  const page = tsv
    .split(/\r?\n/)
    .slice(1)
    .map((line) => line.split("\t"))
    .find((cells) => cells[0] === "1");
  return {
    width: Number(page?.[8]) || 0,
    height: Number(page?.[9]) || 0,
  };
}

function parseKryptonBookingScreenshot(
  tsv: string,
  text: string,
  targeted: BookingOcrZones = {},
): Partial<JobDraft> & { division?: Division } {
  const words = wordsFromTsv(tsv);
  const page = ocrPageSize(tsv);
  if (!page.width || !page.height || page.width / page.height < 2.4) return {};
  const normalizedText = normalizeHeading(text);
  if (
    !normalizedText.includes("pcbturntime") &&
    !normalizedText.includes("customerduedatefinal") &&
    !normalizedText.includes("jobmatchid")
  ) {
    return {};
  }
  const zone = (
    left: number,
    right: number,
    top: number,
    bottom: number,
  ) =>
    words
      .filter((word) => {
        const x = (word.left + word.width / 2) / page.width;
        const y = (word.top + word.height / 2) / page.height;
        return x >= left && x <= right && y >= top && y <= bottom;
      })
      .sort((a, b) => a.top - b.top || a.left - b.left)
      .map((word) => word.text)
      .join(" ")
      .replace(/[|{}\[\]()]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  const targetedValue = (field: BookingOcrZone) =>
    cleanImportedCell(targeted[field] ?? "")
      .replace(/^[|\s]+|[|\s]+$/g, "")
      .trim();
  const identifier = (value: string) => value.match(/\d{5,}/)?.[0] ?? "";
  const jobMatchId =
    identifier(targetedValue("jobMatchId")) ||
    identifier(zone(0.88, 1, 0, 0.09)) ||
    text.match(/\bJob\s*Match\s*ID\s*[:#-]?\s*(\d{5,})\b/i)?.[1] ||
    "";
  const jobNumberId =
    identifier(targetedValue("jobNumberId")) ||
    identifier(zone(0, 0.105, 0.19, 0.285));
  const jobNumber =
    jobMatchId && jobNumberId && jobMatchId !== jobNumberId
      ? `${jobMatchId} - Child Job`
      : jobMatchId || jobNumberId;
  const rawProjectName =
    targetedValue("projectName") ||
    cleanImportedCell(zone(0.325, 0.55, 0.43, 0.52));
  const namePartMatch = rawProjectName.match(
    /^(.+?)\s+Rev\s+([A-Z0-9.-]{1,8})\s*$/i,
  );
  const projectName = namePartMatch && plausiblePn(namePartMatch[1])
    ? `${namePartMatch[1].toUpperCase()} Rev ${namePartMatch[2].toUpperCase()}`
    : rawProjectName;
  const projectPartNumber =
    firstPlausibleOcrValue(
      [targetedValue("projectPartNumber"), zone(0.55, 0.715, 0.43, 0.52), namePartMatch?.[1]],
      plausiblePn,
    );
  const rev = firstPlausibleOcrValue(
    [
      targetedValue("rev").replace(/^Cc$/i, "C"),
      cleanImportedCell(zone(0.715, 0.78, 0.43, 0.52)).match(/\b[A-Z0-9.-]{1,8}\b/i)?.[0],
      namePartMatch?.[2],
    ],
    plausibleRev,
  ).toUpperCase();
  const projectTypeValue =
    targetedValue("projectType") || zone(0.785, 1, 0.285, 0.41);
  const projectType = projectTypes.find((type) =>
    normalizeHeading(projectTypeValue).includes(normalizeHeading(type)),
  );
  const customerDueDate = normalizeUploadedDate(
    targetedValue("customerDueDate") || zone(0.785, 1, 0.665, 0.77),
  );
  const pcbTurnTime =
    targetedValue("fabricationTurnDays").match(/\d+/)?.[0] ??
    text.match(/\bPCB\s*Turntime[\s\S]{0,120}?(\d+)\s*Days?\b/i)?.[1] ??
    zone(0.785, 0.895, 0.905, 0.985).match(/\b\d+\b/)?.[0] ??
    "";
  const assemblyTurnTime =
    targetedValue("assemblyTurnDays").match(/\d+/)?.[0] ??
    zone(0.895, 1, 0.905, 0.985).match(/\b\d+\b/)?.[0] ??
    "";
  const divisionValue = targetedValue("division") || text;
  const poNumber = (
    targetedValue("poNumber") || cleanImportedCell(zone(0, 0.115, 0.665, 0.73))
  ).replace(/(?<=[A-Za-z])[._](?=\d)/g, "-");
  return {
    division: /\baerospace\b/i.test(divisionValue)
      ? "Aerospace"
      : /\bcommercial\b/i.test(divisionValue)
        ? "Commercial"
        : undefined,
    customer: targetedValue("customer") || cleanImportedCell(zone(0.1, 0.325, 0.325, 0.39)),
    jobNumber,
    ksid: cleanImportedKsid(targetedValue("ksid") || zone(0, 0.105, 0.325, 0.39)),
    pnName: projectName,
    pn: projectPartNumber,
    rev,
    quantity:
      targetedValue("quantity").match(/\d+/)?.[0] ??
      zone(0, 0.105, 0.43, 0.52).match(/\b\d+\b/)?.[0] ??
      "",
    projectType: projectType ?? "",
    contact: targetedValue("contact") || cleanImportedCell(zone(0.325, 0.55, 0.325, 0.39)),
    customerDueDate,
    poNumber,
    quoteNumber:
      targetedValue("quoteNumber").match(/\d+/)?.[0] ??
      cleanImportedCell(zone(0.115, 0.17, 0.665, 0.73)),
    fabricationTurnDays: pcbTurnTime,
    assemblyTurnDays: assemblyTurnTime,
  };
}

function parseLegacyRowsFromTsv(tsv: string) {
  const words = wordsFromTsv(tsv);
  const ksidHeader = words.find(
    (word) => normalizeHeading(word.text) === "ksid",
  );
  if (!ksidHeader) return [] as LegacyImportRow[];
  const headerWords = words.filter(
    (word) => {
      // Booking screenshots frequently wrap headings such as "PN Name" and
      // "Scheduled Ship Date" onto two lines. Keep the whole header band,
      // rather than only words sharing KSID's exact baseline.
      const tolerance = Math.max(28, ksidHeader.height * 2.2);
      return (
        word.top >= ksidHeader.top - tolerance &&
        word.top <= ksidHeader.top + Math.max(10, ksidHeader.height * 0.6)
      );
    },
  );
  const sortedHeaders = headerWords
    .filter((word) => {
      const normalized = normalizeHeading(word.text);
      return normalized.length > 1 || word.text.includes("#");
    })
    .sort((a, b) => a.left - b.left);
  const headerAnchor = (aliases: string[]) => {
    const normalizedAliases = aliases.map(normalizeHeading);
    for (let start = 0; start < sortedHeaders.length; start += 1) {
      let combined = "";
      for (
        let end = start;
        end < Math.min(start + 4, sortedHeaders.length);
        end += 1
      ) {
        const previous = end > start ? sortedHeaders[end - 1] : undefined;
        const current = sortedHeaders[end];
        if (
          previous &&
          current.left - (previous.left + previous.width) >
            Math.max(45, current.height * 3)
        ) {
          break;
        }
        combined += normalizeHeading(current.text);
        if (normalizedAliases.includes(combined)) return current === sortedHeaders[start]
          ? current.left
          : sortedHeaders[start].left;
      }
    }
    return NaN;
  };
  const anchors = [
    {
      field: "Customer Sub-Category / Folder",
      left: headerAnchor([
        "Customer Sub-Category / Folder",
        "Customer Sub-Category",
        "Customer Folder",
        "Customer Name",
        "Customer",
      ]),
    },
    {
      field: "Job #",
      left: headerAnchor(["Job Number", "Job #", "Job No"]),
    },
    { field: "KSID", left: ksidHeader.left },
    {
      field: "PN Name",
      left: headerAnchor(["PN Name", "Part Name", "Job Name"]),
    },
    {
      field: "Project Type",
      left: headerAnchor(["Project Type", "Job Type", "Job Types", "Type"]),
    },
    {
      field: "PN",
      left: headerAnchor(["PN", "PN#", "Part #", "Part Number"]),
    },
    { field: "REV", left: headerAnchor(["REV", "Revision"]) },
    { field: "QTY", left: headerAnchor(["QTY", "Quantity"]) },
    {
      field: "Due Date",
      left: headerAnchor([
        "Customer Due Date",
        "Scheduled Ship Date",
        "Schedule Ship Date",
        "Scheduled Ship",
        "Due Date",
      ]),
    },
    {
      field: "Contact",
      left: headerAnchor(["POC", "Point of Contact", "Contact"]),
    },
    {
      field: "Quote#",
      left: headerAnchor(["Quote#", "Quote Number", "Quote"]),
    },
    { field: "Status", left: headerAnchor(["Status"]) },
  ]
    .filter((anchor) => Number.isFinite(anchor.left))
    .sort((a, b) => a.left - b.left);
  if (anchors.length < 6) return [] as LegacyImportRow[];
  const headerBottom = Math.max(
    ...headerWords.map((word) => word.top + word.height),
  );
  const dataWords = words
    .filter((word) => word.top + word.height / 2 > headerBottom + 1)
    .sort((a, b) => a.top - b.top || a.left - b.left);
  const grouped: OcrWord[][] = [];
  for (const word of dataWords) {
    const center = word.top + word.height / 2;
    const current = grouped.at(-1);
    const currentCenter = current
      ? current.reduce((sum, item) => sum + item.top + item.height / 2, 0) /
        current.length
      : -999;
    if (!current || Math.abs(center - currentCenter) > Math.max(7, word.height)) {
      grouped.push([word]);
    } else {
      current.push(word);
    }
  }
  return grouped
    .map((line, index) => {
      const cells = new Map<string, OcrWord[]>();
      line.forEach((word) => {
        const center = word.left + word.width / 2;
        const column = anchors.reduce(
          (matched, anchor, columnIndex) =>
            center >= anchor.left ? columnIndex : matched,
          0,
        );
        const field = anchors[Math.min(anchors.length - 1, column)].field;
        cells.set(field, [...(cells.get(field) ?? []), word]);
      });
      const record = Object.fromEntries(
        anchors.map(({ field }) => [
          field,
          (cells.get(field) ?? [])
          .sort((a, b) => a.left - b.left)
          .map((word) => word.text)
          .join(" ")
          .trim(),
        ]),
      );
      return legacyRowFromRecord(record, index + 2);
    })
    .filter((row): row is LegacyImportRow => Boolean(row));
}

function parseLegacyRowsFromText(text: string) {
  return text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(
      (line) =>
        line &&
        !/customer.*job.*ksid.*(?:pn|part).*rev.*project.*due/i.test(line),
    )
    .map((line, index) => {
      const dateMatch = line.match(
        /\b(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4})\b/,
      );
      if (!dateMatch) return null;
      const withoutDate = line.replace(dateMatch[0], "").trim();
      const projectType = [...projectTypes]
        .sort((a, b) => b.length - a.length)
        .find((type) =>
          new RegExp(`${type.replaceAll(" ", "\\s+")}$`, "i").test(withoutDate),
        );
      if (!projectType) return null;
      const prefix = withoutDate
        .replace(
          new RegExp(`${projectType.replaceAll(" ", "\\s+")}$`, "i"),
          "",
        )
        .trim();
      const tokens = prefix.split(/\s+/).map(cleanImportedCell).filter(Boolean);
      if (tokens.length < 5) return null;
      return legacyRowFromRecord(
        {
          "Customer Sub-Category / Folder": tokens
            .slice(0, tokens.length - 4)
            .join(" "),
          "Job #": tokens.at(-4),
          KSID: tokens.at(-3),
          PN: tokens.at(-2),
          REV: tokens.at(-1),
          "Project Type": projectType,
          "Due Date": dateMatch[0],
        },
        index + 2,
      );
    })
    .filter((row): row is LegacyImportRow => Boolean(row));
}

function normalizeHeading(value: string) {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function normalizeUploadedDate(value: unknown) {
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  const text = String(value ?? "").trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(text)) return text.slice(0, 10);
  const match = text.match(/(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})/);
  if (!match) return "";
  const year = match[3].length === 2 ? `20${match[3]}` : match[3];
  return `${year}-${match[1].padStart(2, "0")}-${match[2].padStart(2, "0")}`;
}

function clipboardTableRecords(text: string) {
  const trimmed = text.trim();
  if (!trimmed) return [] as Record<string, unknown>[];
  const workbook = XLSX.read(trimmed, { type: "string", cellDates: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet) return [] as Record<string, unknown>[];
  return XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
    defval: "",
    raw: false,
    dateNF: "m/d/yyyy",
  });
}

type ParsedProjectDraft = Partial<JobDraft> & {
  division?: Division;
  polymerics?: boolean;
  externalTesting?: boolean;
  faiReport?: boolean;
  otherProcess?: boolean;
};

function projectDraftFromRecord(record: Record<string, unknown>): ParsedProjectDraft {
  const row = Object.fromEntries(
    Object.entries(record).map(([key, value]) => [normalizeHeading(key), value]),
  );
  const value = (...keys: string[]) =>
    keys
      .map((key) => row[normalizeHeading(key)])
      .find((item) => item !== undefined && String(item).trim()) ?? "";
  const divisionValue = String(value("Division", "Business Section"));
  const typeValue = String(value("Project Type", "Type"));
  const statusValue = String(value("Status"));
  const special = String(value("Special Processes", "Special Process"));
  return {
    division: /aerospace/i.test(divisionValue)
      ? "Aerospace"
      : /commercial/i.test(divisionValue)
        ? "Commercial"
        : undefined,
    customer: String(
      value("Customer Sub-Category / Folder", "Customer Sub-Category", "Customer", "Customer Name"),
    ),
    jobNumber: String(value("Job #", "Job Number", "Job No")),
    ksid: String(value("KSID")),
    pnName: String(value("PN Name", "Part Name", "Job Name")),
    pn: String(value("PN", "PN#", "Part Number", "Part #")),
    rev: String(value("Rev", "Revision")),
    quantity: String(value("QTY", "Quantity")),
    projectType:
      projectTypes.find(
        (item) => item.toLowerCase() === typeValue.toLowerCase(),
      ) ?? matchingProjectType(value("Job Type", "Job Types")),
    contact: String(value("Contact", "POC", "Point of Contact")),
    customerDueDate: normalizeUploadedDate(
      value("Customer Due Date", "Due Date"),
    ),
    poNumber: String(value("PO#", "PO Number", "PO")),
    quoteNumber: String(value("Quote#", "Quote Number", "Quote")),
    status:
      jobStatuses.find(
        (item) => item.toLowerCase() === statusValue.toLowerCase(),
      ) ?? "",
    createdDate: normalizeUploadedDate(
      value("Project Creation Date", "Creation Date"),
    ),
    fabricationTurnDays:
      String(value("Fabrication Turn Time", "Fab Turn Time")).match(/\d+/)?.[0] ?? "",
    assemblyTurnDays:
      String(value("Assembly Turn Time")).match(/\d+/)?.[0] ?? "",
    polymericsTurnDays:
      String(value("Polymerics Turn Time")).match(/\d+/)?.[0] ?? "",
    externalTestingTurnDays:
      String(value("External Testing Turn Time")).match(/\d+/)?.[0] ?? "",
    smtDays:
      String(value("SMT Turn Time", "SMT Days")).match(/\d+/)?.[0] ?? "",
    polymerics:
      /polymerics/i.test(special) || Boolean(value("Polymerics Turn Time")),
    externalTesting:
      /external testing/i.test(special) ||
      Boolean(value("External Testing Turn Time")),
    faiReport: /\bfai\s*report\b/i.test(special) || Boolean(value("FAI Report Turn Time")),
    faiReportTurnDays: String(value("FAI Report Turn Time","FAI Turn Time")).match(/\d+/)?.[0] ?? "",
    otherProcess: /\bother(?:s)?\b/i.test(special),
    otherSpecialProcess: String(
      value("Other Special Process", "Others", "Other"),
    ),
    otherSpecialProcessTurnDays:
      String(value("Other Turn Time", "Others Turn Time")).match(/\d+/)?.[0] ?? "",
  };
}

function extractOcrValue(text: string, labels: string[]) {
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  const isTableHeader = (line: string) => {
    const headerSignals = [
      /\bksid\b/i,
      /\b(?:pn|part\s*number)\b/i,
      /\brev(?:ision)?\b/i,
      /project\s*type/i,
      /(?:due\s*date|schedul(?:ed|e)\s*ship(?:\s*date)?)/i,
    ];
    return headerSignals.filter((pattern) => pattern.test(line)).length >= 3;
  };

  for (const label of labels) {
    const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const expression = new RegExp(
      `^${escaped}(?:\\s*[:=]\\s*|\\s+)(.+)$`,
      "i",
    );
    for (let index = 0; index < lines.length; index += 1) {
      const line = lines[index];
      if (isTableHeader(line)) continue;
      const found = line.match(expression);
      if (found?.[1]) return found[1].trim();
      if (new RegExp(`^${escaped}\\s*[:=]?$`, "i").test(line)) {
        const nextLine = lines[index + 1];
        if (nextLine && !isTableHeader(nextLine)) return nextLine.trim();
      }
    }
  }
  return "";
}

function parseBookingScreenshotLabels(text: string): Partial<JobDraft> {
  const normalized = text.replace(/[|]/g, " ").replace(/[–—]/g, "-");
  const capture = (pattern: RegExp) =>
    cleanImportedCell(normalized.match(pattern)?.[1] ?? "");

  // These patterns cover email subject/summary lines as well as labeled
  // booking fields. They intentionally require the field label so unrelated
  // numbers in dates, timestamps, or message text are not imported.
  return {
    poNumber: capture(/\bPO\s*(?:#|No\.?|Number)?\s*[:=\-]?\s*(\d{4,})\b/i),
    quoteNumber: capture(
      /\bQuote\s*(?:#|No\.?|Number)?\s*[:=\-]?\s*(\d{3,})\b/i,
    ),
    jobNumber: capture(
      /\bJob\s*(?:#|No\.?|Number)?\s*[:=\-]?\s*(\d{4,})\b/i,
    ),
    ksid: cleanImportedKsid(
      capture(/\bKSID\s*(?:#|No\.?)?\s*[:=\-]?\s*(\d{4,})\b/i),
    ),
    quantity: capture(/\b(?:QTY|Quantity)\s*[:=\-]?\s*(\d+)\b/i),
    pnName: capture(
      /\b(?:PN\s*Name|Part\s*Name|Job\s*Name)\s*[:=\-]?\s*([^\n\r]+?)(?=\s{2,}|\s+PN\s*(?:#|No\.?|Number)\b|$)/i,
    ),
    pn: capture(
      /\b(?:PN(?!\s*Name\b)|Part\s*(?:#|No\.?|Number))\s*(?:#|No\.?)?\s*[:=\-]?\s*([A-Z0-9][A-Z0-9._\-/]*)\b/i,
    ),
    rev: capture(/\bREV(?:ision)?\s*[:=\-]?\s*([A-Z0-9.-]+)\b/i),
    customerDueDate: normalizeUploadedDate(
      capture(
        /\b(?:Customer\s+Due\s+Date|Scheduled?\s+Ship(?:\s+Date)?|Due\s+Date)\s*[:=\-]?\s*(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4})\b/i,
      ),
    ),
  };
}

function parseBookingProjectName(text: string): Pick<
  Partial<JobDraft>,
  "pnName" | "pn" | "rev"
> {
  const normalized = text.replace(/[|]/g, " ").replace(/[–—]/g, "-");
  const projectLine = normalized.match(
    /(?:^|\n)\s*PROJECT\s*NAME\s*[:=\-]?\s*([^\n\r]+)/i,
  )?.[1];
  const subjectPn = normalized.match(
    /\bQuote\s*\d+\s*-\s*([A-Z0-9][A-Z0-9._\-/]*\d[A-Z0-9._\-/]*)\s*-\s*Job\b/i,
  )?.[1];
  if (!projectLine) {
    return { pn: cleanImportedCell(subjectPn) };
  }

  const [nameSide, ...partSegments] = projectLine.split(/\s*\/\s*/);
  const partSide = partSegments.join("/").trim();
  const partMatch = partSide.match(
    /^([A-Z0-9][A-Z0-9._\-/]*\d[A-Z0-9._\-/]*?)(?:\s+(?:REV(?:ision)?\s*)?([A-Z0-9.-]{1,8}))?\s*$/i,
  );
  return {
    pnName: cleanImportedCell(nameSide),
    pn: cleanImportedCell(partMatch?.[1] || subjectPn),
    rev: cleanImportedCell(partMatch?.[2]),
  };
}

function firstPlausibleOcrValue(
  values: Array<unknown>,
  isPlausible: (value: string) => boolean,
) {
  return values
    .map(cleanImportedCell)
    .find((value) => value && isPlausible(value)) ?? "";
}

function plausiblePnName(value: string) {
  const normalized = normalizeHeading(value);
  return (
    /[a-z]/i.test(value) &&
    !/^(?:pnname|partname|jobname|projecttype|pn|rev|qty|quantity)$/i.test(
      normalized,
    ) &&
    value.length <= 100
  );
}

function plausiblePn(value: string) {
  const compact = value.replace(/\s+/g, "");
  return (
    /[a-z0-9]/i.test(compact) &&
    /\d/.test(compact) &&
    !/^(?:pn|rev|qty|quantity|projecttype)$/i.test(normalizeHeading(compact)) &&
    compact.length >= 4 &&
    compact.length <= 64
  );
}

function plausibleRev(value: string) {
  const compact = value.replace(/\s+/g, "");
  return (
    /^[a-z0-9][a-z0-9.-]{0,7}$/i.test(compact) &&
    !/^(?:rev|qty|pn|type|project)$/i.test(compact)
  );
}

function parseProjectOcrTable(text: string): Partial<JobDraft> {
  const lines = text
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
  const headerIndex = lines.findIndex((line) => {
    const headerSignals = [
      /\bksid\b/i,
      /\brev(?:ision)?\b/i,
      /project\s*type/i,
      /(?:due\s*date|schedul(?:ed|e)\s*ship(?:\s*date)?)/i,
    ];
    return headerSignals.filter((pattern) => pattern.test(line)).length >= 3;
  });
  const hasQuantityHeader =
    headerIndex >= 0 && /\b(?:qty|quantity)\b/i.test(lines[headerIndex]);
  const candidates = headerIndex >= 0 ? lines.slice(headerIndex + 1) : lines;
  const row = candidates.find((line) => {
    const cells = line.split(/\s+/).filter(Boolean);
    return cells.length >= 4 && /\d/.test(cells[0]);
  });
  if (!row) return {};
  const dueMatch = row.match(/\b\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}\b/);
  const withoutDate = dueMatch ? row.replace(dueMatch[0], "").trim() : row;
  const cleanCell = (value: string) =>
    value
      .trim()
      .replace(/^[‘’“”'"|`]+/, "")
      .replace(/[‘’“”'"|`]+$/, "");
  const tokens = withoutDate.split(/\s+/).filter(Boolean).map(cleanCell);
  const typeStart = hasQuantityHeader ? 5 : 4;
  const typeText = tokens.slice(typeStart).join(" ");
  const projectType = projectTypes.find(
    (type) => normalizeHeading(type) === normalizeHeading(typeText),
  );
  return {
    jobNumber: tokens[0] ?? "",
    ksid: tokens[1] ?? "",
    pn: tokens[2] ?? "",
    rev: tokens[3] ?? "",
    quantity: hasQuantityHeader ? (tokens[4] ?? "") : "",
    projectType: projectType ?? "",
    customerDueDate: normalizeUploadedDate(dueMatch?.[0] ?? ""),
  };
}

async function recognizeScreenshotData(
  file: File,
  pageSegmentationMode?: import("tesseract.js").PSM | string,
  includeSparseRecognition = false,
) {
  const tesseract = (
    await import("tesseract.js/dist/tesseract.esm.min.js")
  ).default;
  // Keep every OCR dependency on this site. The browser defaults point to
  // third-party CDNs, which are unavailable in the hosted Sites runtime and
  // caused every image import to fail before recognition started.
  const worker = await tesseract.createWorker("eng", tesseract.OEM.LSTM_ONLY, {
    workerPath: "/tesseract/worker.min.js",
    corePath: "/tesseract/core",
    langPath: "/tesseract/lang",
    gzip: false,
    workerBlobURL: false,
  });
  await worker.setParameters({
    tessedit_pageseg_mode:
      (pageSegmentationMode ??
        tesseract.PSM.SINGLE_BLOCK) as import("tesseract.js").PSM,
    preserve_interword_spaces: "1",
    user_defined_dpi: "300",
  });

  let image: File | HTMLCanvasElement = file;
  const greenBands: Array<{ top: number; bottom: number }> = [];
  const bookingZoneCanvases: Partial<
    Record<BookingOcrZone, HTMLCanvasElement>
  > = {};
  if (typeof createImageBitmap === "function") {
    try {
      const bitmap = await createImageBitmap(file);
      const scale = Math.max(2, Math.min(4, 1800 / bitmap.width));
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(bitmap.width * scale);
      canvas.height = Math.round(bitmap.height * scale);
      const context = canvas.getContext("2d");
      if (context) {
        context.imageSmoothingEnabled = true;
        context.imageSmoothingQuality = "high";
        context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
        bookingOcrZoneDefinitions.forEach((definition) => {
          const sourceX = Math.round(canvas.width * definition.left);
          const sourceY = Math.round(canvas.height * definition.top);
          const sourceWidth = Math.max(
            1,
            Math.round(canvas.width * (definition.right - definition.left)),
          );
          const sourceHeight = Math.max(
            1,
            Math.round(canvas.height * (definition.bottom - definition.top)),
          );
          const magnification = 2.5;
          const padding = 24;
          const crop = document.createElement("canvas");
          crop.width = Math.round(sourceWidth * magnification) + padding * 2;
          crop.height = Math.round(sourceHeight * magnification) + padding * 2;
          const cropContext = crop.getContext("2d");
          if (!cropContext) return;
          cropContext.fillStyle = "#fff";
          cropContext.fillRect(0, 0, crop.width, crop.height);
          cropContext.imageSmoothingEnabled = true;
          cropContext.imageSmoothingQuality = "high";
          cropContext.drawImage(
            canvas,
            sourceX,
            sourceY,
            sourceWidth,
            sourceHeight,
            padding,
            padding,
            Math.round(sourceWidth * magnification),
            Math.round(sourceHeight * magnification),
          );
          const cropData = cropContext.getImageData(
            padding,
            padding,
            crop.width - padding * 2,
            crop.height - padding * 2,
          );
          const histogram = new Array<number>(256).fill(0);
          let luminanceTotal = 0;
          for (let index = 0; index < cropData.data.length; index += 4) {
            const luminance = Math.max(
              0,
              Math.min(
                255,
                Math.round(
                  cropData.data[index] * 0.2126 +
                    cropData.data[index + 1] * 0.7152 +
                    cropData.data[index + 2] * 0.0722,
                ),
              ),
            );
            histogram[luminance] += 1;
            luminanceTotal += luminance;
          }
          const pixelCount = Math.max(1, cropData.data.length / 4);
          const percentile = (ratio: number) => {
            const target = pixelCount * ratio;
            let total = 0;
            for (let value = 0; value < histogram.length; value += 1) {
              total += histogram[value];
              if (total >= target) return value;
            }
            return 255;
          };
          const low = percentile(0.01);
          const high = Math.max(low + 1, percentile(0.99));
          const invert = luminanceTotal / pixelCount < 105;
          for (let index = 0; index < cropData.data.length; index += 4) {
            const luminance =
              cropData.data[index] * 0.2126 +
              cropData.data[index + 1] * 0.7152 +
              cropData.data[index + 2] * 0.0722;
            const stretched = Math.max(
              0,
              Math.min(255, Math.round(((luminance - low) * 255) / (high - low))),
            );
            const grayscale = invert ? 255 - stretched : stretched;
            cropData.data[index] = grayscale;
            cropData.data[index + 1] = grayscale;
            cropData.data[index + 2] = grayscale;
          }
          cropContext.putImageData(cropData, padding, padding);
          bookingZoneCanvases[definition.field] = crop;
        });
        const imageData = context.getImageData(
          0,
          0,
          canvas.width,
          canvas.height,
        );
        const coloredRows = Array.from(
          { length: canvas.height },
          (_, y) => {
            let colored = 0;
            let green = 0;
            let dark = 0;
            let sampled = 0;
            const step = Math.max(1, Math.floor(canvas.width / 180));
            for (let x = 0; x < canvas.width; x += step) {
              const offset = (y * canvas.width + x) * 4;
              const red = imageData.data[offset];
              const channelGreen = imageData.data[offset + 1];
              const blue = imageData.data[offset + 2];
              const maximum = Math.max(red, channelGreen, blue);
              const minimum = Math.min(red, channelGreen, blue);
              const luminance =
                red * 0.2126 + channelGreen * 0.7152 + blue * 0.0722;
              if (maximum - minimum > 38 && maximum > 95) colored += 1;
              if (luminance < 75) dark += 1;
              if (
                channelGreen > 105 &&
                channelGreen > red * 1.35 &&
                channelGreen > blue * 1.18
              ) {
                green += 1;
              }
              sampled += 1;
            }
            return {
              colored: colored / Math.max(1, sampled) > 0.16,
              green: green / Math.max(1, sampled) > 0.16,
              dark: dark / Math.max(1, sampled) > 0.12,
            };
          },
        );
        let greenStart = -1;
        coloredRows.forEach((row, y) => {
          if (row.green && greenStart < 0) greenStart = y;
          if ((!row.green || y === coloredRows.length - 1) && greenStart >= 0) {
            const bottom = row.green ? y + 1 : y;
            if (bottom - greenStart >= 4) {
              greenBands.push({ top: greenStart, bottom });
            }
            greenStart = -1;
          }
        });
        if (pageSegmentationMode !== "4") {
          for (let index = 0; index < imageData.data.length; index += 4) {
            const pixelIndex = index / 4;
            const y = Math.floor(pixelIndex / canvas.width);
            const red = imageData.data[index];
            const channelGreen = imageData.data[index + 1];
            const blue = imageData.data[index + 2];
            const maximum = Math.max(red, channelGreen, blue);
            const minimum = Math.min(red, channelGreen, blue);
            const luminance =
              red * 0.2126 + channelGreen * 0.7152 + blue * 0.0722;
            const inColoredRow = coloredRows[y]?.colored;
            const inDarkRow = coloredRows[y]?.dark;
            const isColoredBackground =
              maximum - minimum > 38 && maximum > 95;
            const isWhiteText =
              inColoredRow && minimum > 215 && maximum - minimum < 25;
            const highContrast = inDarkRow
              ? luminance >= 145
                ? 0
                : 255
              : isWhiteText
                ? 0
                : isColoredBackground
                  ? 255
                  : luminance >= 170
                    ? 255
                    : 0;
            imageData.data[index] = highContrast;
            imageData.data[index + 1] = highContrast;
            imageData.data[index + 2] = highContrast;
          }
          context.putImageData(imageData, 0, 0);
        }
        image = canvas;
      }
      bitmap.close();
    } catch {
      image = file;
    }
  }

  try {
    const result = await worker.recognize(
      image,
      {},
      { text: true, tsv: true },
    );
    let sparseText = "";
    let sparseTsv = "";
    if (includeSparseRecognition) {
      await worker.setParameters({
        tessedit_pageseg_mode:
          tesseract.PSM.SPARSE_TEXT as import("tesseract.js").PSM,
      });
      const sparseResult = await worker.recognize(
        image,
        {},
        { text: true, tsv: true },
      );
      sparseText = sparseResult.data.text;
      sparseTsv = sparseResult.data.tsv ?? "";
    }
    const bookingZones: BookingOcrZones = {};
    const bookingSignals = normalizeHeading(
      `${result.data.text}\n${sparseText}`,
    );
    if (
      bookingZoneCanvases.jobMatchId &&
      (bookingSignals.includes("jobmatchid") ||
        bookingSignals.includes("customerduedatefinal") ||
        bookingSignals.includes("pcbturntime"))
    ) {
      for (const definition of bookingOcrZoneDefinitions) {
        const crop = bookingZoneCanvases[definition.field];
        if (!crop) continue;
        await worker.setParameters({
          tessedit_pageseg_mode:
            tesseract.PSM.SINGLE_LINE as import("tesseract.js").PSM,
          tessedit_char_whitelist: definition.whitelist ?? "",
          preserve_interword_spaces: "1",
        });
        const zoneResult = await worker.recognize(crop, {}, { text: true });
        bookingZones[definition.field] = zoneResult.data.text
          .replace(/\s+/g, " ")
          .trim();
      }
    }
    return {
      text: result.data.text,
      tsv: result.data.tsv ?? "",
      sparseText,
      sparseTsv,
      greenBands,
      bookingZones,
    };
  } finally {
    await worker.terminate();
  }
}

async function recognizeScreenshot(file: File) {
  return (await recognizeScreenshotData(file)).text;
}

type ShortageOcrField =
  | "kspNumber"
  | "quantity"
  | "pnNumber"
  | "dueDate";

function shortageDueMetadata(value: unknown) {
  const text = String(value ?? "").trim();
  const customerSupplied = /customer\s*supplied/i.test(text);
  const obsolete = /\bobsolete\b/i.test(text);
  return {
    dueDate: normalizeUploadedDate(text),
    customerSupplied,
    comments: obsolete ? OBSOLETE_COMMENT : "",
  };
}

function shortageItemsFromRecords(records: Record<string, unknown>[]) {
  return records.reduce<ShortageItem[]>((items, row) => {
      const normalized = Object.fromEntries(
        Object.entries(row).map(([key, value]) => [normalizeHeading(key), value]),
      );
      const dueValue = String(
        normalized.duedate || normalized.due || normalized.eta || "",
      );
      const pnNumber = String(
        normalized.manufacturerpartno ||
          normalized.pn ||
          normalized.pnnumber ||
          normalized.partnumber ||
          "",
      );
      if (/\bpcb\b/i.test(dueValue) || /^\s*pcb(?:\b|[-_])/i.test(pnNumber)) {
        return items;
      }
      const due = shortageDueMetadata(dueValue);
      const item: ShortageItem = {
        id: makeId("shortage"),
        kspNumber: String(
          normalized.kspartno || normalized.ksp || normalized.kspnumber || "",
        ),
        pnNumber,
        quantity: String(
          normalized.shortageqty || normalized.qty || normalized.quantity || "",
        ),
        dueDate: due.dueDate,
        comments: due.comments,
        customerSupplied: due.customerSupplied,
        complete: false,
      };
      if (
        item.kspNumber ||
        item.pnNumber ||
        item.quantity ||
        item.dueDate ||
        item.customerSupplied ||
        item.comments
      ) {
        items.push(item);
      }
      return items;
    }, []);
}

function shortageItemsFromClipboard(text: string) {
  return shortageItemsFromRecords(clipboardTableRecords(text));
}

function parseShortageRowsFromTsv(
  tsv: string,
  greenBands: Array<{ top: number; bottom: number }> = [],
) {
  const words = wordsFromTsv(tsv);
  const findSignal = (test: (normalized: string) => boolean) =>
    words.find((word) => test(normalizeHeading(word.text)));
  const kspHeader = findSignal(
    (value) =>
      value === "ks" ||
      value === "ksp" ||
      value === "kspart" ||
      value === "kspartno" ||
      value === "kspnumber",
  );
  const pnHeader = findSignal(
    (value) => value === "manufacturer" || value === "manufacturerpartno",
  );
  const quantityHeader = findSignal(
    (value) =>
      value === "shortage" ||
      value === "shortageqty" ||
      value === "qty" ||
      value === "quantity",
  );
  const dueHeader = findSignal(
    (value) => value === "due" || value === "duedate",
  );
  if (!kspHeader || !pnHeader || !quantityHeader || !dueHeader) {
    return [] as ShortageItem[];
  }

  const anchors = [
    { field: "kspNumber" as const, word: kspHeader },
    {
      field: "pnNumber" as const,
      word: pnHeader,
    },
    {
      field: "quantity" as const,
      word: quantityHeader,
    },
    {
      field: "dueDate" as const,
      word: dueHeader,
    },
  ]
    .map((anchor) => ({
      ...anchor,
      center: anchor.word.left + anchor.word.width / 2,
    }))
    .sort((a, b) => a.center - b.center);

  const headerBottom = Math.max(
    ...anchors.map((anchor) => anchor.word.top + anchor.word.height),
  );
  const dataWords = words
    .filter((word) => word.top + word.height / 2 > headerBottom + 1)
    .sort((a, b) => a.top - b.top || a.left - b.left);
  const groupedRows: OcrWord[][] = [];
  for (const word of dataWords) {
    const center = word.top + word.height / 2;
    const row = groupedRows.at(-1);
    const rowCenter = row
      ? row.reduce((sum, item) => sum + item.top + item.height / 2, 0) /
        row.length
      : -999;
    if (!row || Math.abs(center - rowCenter) > Math.max(8, word.height)) {
      groupedRows.push([word]);
    } else {
      row.push(word);
    }
  }

  const parsedRows = groupedRows
    .map((row) => {
      const rowCenter =
        row.reduce(
          (sum, item) => sum + item.top + item.height / 2,
          0,
        ) / row.length;
      if (
        greenBands.some(
          (band) => rowCenter >= band.top && rowCenter <= band.bottom,
        )
      ) {
        return null;
      }
      const cells = new Map<ShortageOcrField, OcrWord[]>(
        anchors.map((anchor) => [anchor.field, []]),
      );
      row.forEach((word) => {
        const center = word.left + word.width / 2;
        const nearest = anchors.reduce((best, anchor) =>
          Math.abs(center - anchor.center) < Math.abs(center - best.center)
            ? anchor
            : best,
        );
        cells.get(nearest.field)?.push(word);
      });
      const value = (field: ShortageOcrField) =>
        (cells.get(field) ?? [])
          .sort((a, b) => a.left - b.left)
          .map((word) => cleanImportedCell(word.text))
          .join(" ")
          .trim();
      const kspNumber = value("kspNumber");
      const pnNumber = value("pnNumber");
      const quantity =
        value("quantity").match(/\d+(?:\.\d+)?/)?.[0] ?? "";
      const dueValue = value("dueDate");
      if (
        /\bpcb\b/i.test(dueValue) ||
        /^\s*pcb(?:\b|[-_])/i.test(pnNumber) ||
        /^\s*pcb\b/i.test(kspNumber)
      ) {
        return null;
      }
      return {
        kspNumber,
        pnNumber,
        quantity,
        dueValue,
      };
    })
    .filter(
      (
        item,
      ): item is {
        kspNumber: string;
        pnNumber: string;
        quantity: string;
        dueValue: string;
      } => Boolean(item),
    );

  const combinedRows: typeof parsedRows = [];
  parsedRows.forEach((row) => {
    const isDueContinuation =
      !row.kspNumber && !row.pnNumber && !row.quantity && Boolean(row.dueValue);
    const previous = combinedRows.at(-1);
    if (isDueContinuation && previous) {
      previous.dueValue = `${previous.dueValue} ${row.dueValue}`.trim();
      return;
    }
    combinedRows.push(row);
  });

  return combinedRows
    .map((row) => {
      const due = shortageDueMetadata(row.dueValue);
      return {
        id: makeId("shortage"),
        kspNumber: row.kspNumber,
        pnNumber: row.pnNumber,
        quantity: row.quantity,
        dueDate: due.dueDate,
        comments: due.comments,
        customerSupplied: due.customerSupplied,
        complete: false,
      } satisfies ShortageItem;
    })
    .filter(
      (item) =>
        item.kspNumber ||
        item.pnNumber ||
        item.quantity ||
        item.dueDate ||
        item.customerSupplied ||
        item.comments,
    );
}

async function parseShortageFile(file: File): Promise<ShortageItem[]> {
  if (file.type.startsWith("image/")) {
    const { text, tsv, greenBands } = await recognizeScreenshotData(file, "4");
    const tableRows = parseShortageRowsFromTsv(tsv, greenBands);
    if (tableRows.length) return tableRows;
    const parsedItems: ShortageItem[] = [];
    text
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter((line) => line && !/ksp.*pn.*(?:qty|quantity).*due/i.test(line))
      .forEach((line) => {
        const due = shortageDueMetadata(line);
        if (
          /^(?:backorder|obsolete|customer\s*supplied)\b/i.test(line) &&
          parsedItems.length
        ) {
          const previous = parsedItems.at(-1)!;
          parsedItems[parsedItems.length - 1] = {
            ...previous,
            customerSupplied:
              previous.customerSupplied || due.customerSupplied,
            dueDate: due.dueDate || previous.dueDate,
            comments: due.comments || previous.comments,
          };
          return;
        }
        const dateMatch = line.match(
          /\b(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4})\b/,
        );
        const withoutDate = (dateMatch
          ? line.replace(dateMatch[0], "").trim()
          : line
        )
          .replace(/\b(?:BACKORDER|OBSOLETE|CUSTOMER\s*SUPPLIED)\b/gi, "")
          .trim();
        const columns = withoutDate
          .split(/\s{2,}|\t/)
          .map((value) => value.trim())
          .filter(Boolean);
        const fallback = withoutDate.split(/\s+/);
        const quantityIndex = fallback.findIndex((value, index) =>
          index > 1 ? /^\d+(?:\.\d+)?$/.test(value) : false,
        );
        const item = {
          id: makeId("shortage"),
          kspNumber: columns[0] ?? fallback[0] ?? "",
          pnNumber:
            columns[1] ??
            (quantityIndex > 1
              ? fallback.slice(1, quantityIndex).join(" ")
              : fallback.slice(1).join(" ")),
          quantity:
            columns[2] ?? (quantityIndex > 1 ? fallback[quantityIndex] : ""),
          dueDate: due.dueDate,
          comments: due.comments,
          customerSupplied: due.customerSupplied,
          complete: false,
        } satisfies ShortageItem;
        if (
          item.kspNumber ||
          item.pnNumber ||
          item.quantity ||
          item.dueDate ||
          item.comments ||
          item.customerSupplied
        ) {
          parsedItems.push(item);
        }
      });
    return parsedItems;
  }

  const workbook = XLSX.read(await file.arrayBuffer(), {
    type: "array",
    cellDates: true,
  });
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(
    workbook.Sheets[workbook.SheetNames[0]],
    { defval: "" },
  );
  return shortageItemsFromRecords(rows);
}

function OldDataImportModal({
  onClose,
  onBook,
  jobs,
  ksidProfiles,
}: {
  onClose: () => void;
  onBook: (job: Job) => void;
  jobs: Job[];
  ksidProfiles: KsidProfile[];
}) {
  const [rows, setRows] = useState<LegacyImportRow[]>([]);
  const [activeIndex, setActiveIndex] = useState(0);
  const [scanState, setScanState] = useState("");
  const [oldDataPaste, setOldDataPaste] = useState("");
  const uploadRef = useRef<HTMLInputElement>(null);
  const current = rows[activeIndex] ?? null;
  const missing = current ? legacyMissingFields(current) : [];
  const missingDivision = Boolean(current && !current.division);
  const bookedCount = rows.filter((row) => row.booked).length;
  const needsInfoCount = rows.filter(
    (row) => !row.booked && (!row.division || legacyMissingFields(row).length),
  ).length;
  const blockedByPendingPcba = Boolean(
    current?.fields.jobNumber.trim().startsWith("5") &&
      rows.some(
        (row) =>
          !row.booked && !row.fields.jobNumber.trim().startsWith("5"),
      ),
  );
  const familySuggestions = useMemo(
    () =>
      Array.from(
        new Set(
          jobs
            .map((job) => job.projectFamilyName?.trim())
            .filter((name): name is string => Boolean(name)),
        ),
      ).sort((a, b) => a.localeCompare(b)),
    [jobs],
  );
  const customerSuggestions = Array.from(
    new Set(
      jobs
        .filter(
          (job) => !current?.division || job.division === current.division,
        )
        .map((job) => job.customer.trim())
        .filter(Boolean),
    ),
  ).sort((a, b) => a.localeCompare(b));
  const eligibleLinkedJobs = (() => {
    if (!current || current.buildLevel === "PCBA") return [];
    const customer = current.fields.customer.trim().toLowerCase();
    return jobs
      .filter((job) => {
        const level = jobBuildLevel(job);
        if (isPartKit(job)) return false;
        const validLevel =
          current.buildLevel === "CCA"
            ? level === "PCBA"
            : level === "CCA" || level === "PCBA";
        return (
          validLevel &&
          job.division === current.division &&
          job.customer.trim().toLowerCase() === customer
        );
      })
      .sort((a, b) =>
        a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }),
      );
  })();

  function applyProfiles(imported: LegacyImportRow[]) {
    return imported.map((row) => {
      const profile = ksidProfileFor(row.fields.ksid, ksidProfiles);
      if (!profile) return row;
      return {
        ...row,
        division: profile.division,
        fields: {
          ...row.fields,
          customer: profile.customer,
          pnName: profile.pnName,
          pn: profile.pn,
          rev: profile.rev,
          contact: profile.contact,
        },
      };
    });
  }

  async function importOldData(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    setScanState(
      file.type.startsWith("image/")
        ? "Scanning every spreadsheet row in the image…"
        : "Reading every spreadsheet row…",
    );
    try {
      let imported: LegacyImportRow[] = [];
      if (file.type.startsWith("image/")) {
        const result = await recognizeScreenshotData(file);
        imported = parseLegacyRowsFromTsv(result.tsv);
        if (!imported.length) imported = parseLegacyRowsFromText(result.text);
      } else {
        const workbook = XLSX.read(await file.arrayBuffer(), {
          type: "array",
          cellDates: false,
        });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const records = XLSX.utils.sheet_to_json<Record<string, unknown>>(
          sheet,
          { defval: "", raw: false, dateNF: "m/d/yyyy" },
        );
        imported = records
          .map((record, index) => legacyRowFromRecord(record, index + 2))
          .filter((row): row is LegacyImportRow => Boolean(row));
      }
      if (!imported.length) {
        setRows([]);
        setScanState(
          "No project rows were detected. Keep the headers visible and try a clearer image or Excel file.",
        );
      } else {
        setRows(sortLegacyBookingRows(applyProfiles(imported)));
        setActiveIndex(0);
        setScanState(
          `${imported.length} job${imported.length === 1 ? "" : "s"} detected. Review and confirm each booking.`,
        );
      }
    } catch {
      setRows([]);
      setScanState(
        "The file could not be read. Try an Excel file or a clear, straight screenshot with the full header row.",
      );
    }
    event.target.value = "";
  }

  function importPastedOldData(text = oldDataPaste) {
    try {
      const imported = clipboardTableRecords(text)
        .map((record, index) => legacyRowFromRecord(record, index + 2))
        .filter((row): row is LegacyImportRow => Boolean(row));
      if (!imported.length) {
        setRows([]);
        setScanState(
          "No old job rows were detected. Include the Excel header row and try again.",
        );
        return;
      }
      const prepared = sortLegacyBookingRows(applyProfiles(imported));
      setOldDataPaste(text);
      setRows(prepared);
      setActiveIndex(0);
      setScanState(
        `${prepared.length} pasted job${prepared.length === 1 ? "" : "s"} detected. Job numbers beginning with 1 are first; job numbers beginning with 5 are last.`,
      );
    } catch {
      setRows([]);
      setScanState(
        "The pasted Excel table could not be read. Include the header row and try again.",
      );
    }
  }

  function updateCurrentField<Key extends keyof JobDraft>(
    key: Key,
    value: JobDraft[Key],
  ) {
    setRows((allRows) =>
      allRows.map((row, index) => {
        const propagateCustomer =
          key === "customer" && index > activeIndex && !row.booked;
        if (index !== activeIndex && !propagateCustomer) return row;
        return {
          ...row,
          fields: {
            ...row.fields,
            [key]: value,
          },
        };
      }),
    );
  }

  function applyCurrentKsid() {
    if (!current) return;
    const value = current.fields.ksid;
    const profile = ksidProfileFor(value, ksidProfiles);
    setRows((allRows) =>
      allRows.map((row, index) => {
        if (profile && index > activeIndex && !row.booked) {
          return {
            ...row,
            fields: { ...row.fields, customer: profile.customer },
          };
        }
        if (index !== activeIndex) return row;
        return {
          ...row,
          division: profile?.division ?? row.division,
          fields: {
            ...row.fields,
            ...(profile
              ? {
                  customer: profile.customer,
                  pnName: profile.pnName,
                  pn: profile.pn,
                  rev: profile.rev,
                  contact: profile.contact,
                }
              : !value.trim()
                ? { customer: "", pnName: "", pn: "", rev: "", contact: "" }
                : {}),
          },
        };
      }),
    );
  }

  function updateCurrentDivision(division: Division) {
    setRows((allRows) =>
      allRows.map((row, index) =>
        index === activeIndex ? { ...row, division } : row,
      ),
    );
  }

  function updateCurrentClassification(
    change: Partial<
      Pick<LegacyImportRow, "buildLevel" | "familyName" | "linkedJobIds">
    >,
  ) {
    setRows((allRows) =>
      allRows.map((row, index) =>
        index === activeIndex
          ? {
              ...row,
              ...change,
              ...(change.buildLevel === "PCBA" ? { linkedJobIds: [] } : {}),
            }
          : row,
      ),
    );
  }

  function goTo(offset: number) {
    if (!rows.length) return;
    setActiveIndex((index) => (index + offset + rows.length) % rows.length);
  }

  function confirmBooking() {
    if (!current || current.booked) return;
    if (blockedByPendingPcba) {
      setScanState(
        "Book every Job# not beginning with 5 first. Job# entries beginning with 5 are always the final booking group.",
      );
      return;
    }
    if (missing.length || missingDivision) {
      const labels = [
        ...(missingDivision ? ["Business section"] : []),
        ...missing.map((key) => legacyFieldLabels[key] ?? key),
      ];
      setScanState(
        `Complete the red fields before booking: ${labels.join(", ")}.`,
      );
      return;
    }
    const fields = current.fields;
    const linkedJobs = eligibleLinkedJobs.filter((job) =>
      current.linkedJobIds.includes(job.id),
    );
    const inheritedFamily = linkedJobs.find((job) => job.familyId);
    const familyName =
      current.familyName.trim() || inheritedFamily?.projectFamilyName || "";
    const familyId = inheritedFamily?.familyId || (familyName
      ? `old-family:${normalizeHeading(
          `${current.division}:${fields.customer}:${familyName}`,
        )}`
      : undefined);
    const assemblyRequirements = Array.from(
      linkedJobs
        .reduce((requirements, linkedJob) => {
          const key = `${jobBuildLevel(linkedJob)}|${linkedJob.pn.trim().toLowerCase()}|${linkedJob.rev.trim().toLowerCase()}`;
          if (!requirements.has(key)) {
            requirements.set(key, {
              id: makeId("job-requirement"),
              inputLevel: jobBuildLevel(linkedJob) as Exclude<BuildLevel, "LRU">,
              ksid: linkedJob.ksid,
              pnName: linkedJob.pnName,
              pn: linkedJob.pn,
              rev: linkedJob.rev,
              quantityPerAssembly: 1,
            });
          }
          return requirements;
        }, new Map<string, AssemblyRequirement>())
        .values(),
    );
    const job: Job = {
      id: makeId("job"),
      entryMethod: "old-data",
      buildLevel: current.buildLevel,
      familyId,
      projectFamilyName: familyName,
      division: current.division as Division,
      customer: fields.customer.trim(),
      jobNumber: fields.jobNumber.trim(),
      ksid: fields.ksid.trim(),
      pnName: fields.pnName.trim(),
      pn: fields.pn.trim(),
      rev: fields.rev.trim(),
      quantity: fields.quantity.trim(),
      projectType: fields.projectType as ProjectType,
      contact: fields.contact.trim(),
      dueDate: addBusinessDays(
        fields.createdDate,
        Number(fields.fabricationTurnDays) + Number(fields.assemblyTurnDays),
      ),
      customerDueDate: fields.customerDueDate,
      poNumber: fields.poNumber.trim(),
      quoteNumber: fields.quoteNumber.trim(),
      status:
        current.buildLevel === "PCBA"
          ? (fields.status as JobStatus)
          : current.buildLevel === "CCA"
            ? "Waiting for PCBAs"
            : "Waiting for CCAs",
      assemblyRecipeId: "",
      assemblyRequirements,
      linkedJobIds: linkedJobs.map((job) => job.id),
      completedQuantity: 0,
      quantityReleases: [],
      mechanicalShipments: [],
      specialProcesses: [],
      otherSpecialProcess: "",
      otherSpecialProcessTurnDays: 0,
      polymericsOptions: [],
      createdDate: fields.createdDate,
      fabricationDockDate: "",
      pcbDockDate: "",
      pcbArrived: false,
      fabricationTurnDays: Number(fields.fabricationTurnDays),
      assemblyTurnDays: Number(fields.assemblyTurnDays),
      polymericsTurnDays: 0,
      externalTestingTurnDays: 0,
      allPartsReceivedDate: "",
      noShortageList: false,
      acceptedPartials: false,
      partialDeliveries: [],
      smtDays: Number(fields.smtDays),
      workflowCompleted: ["project-creation"],
      shortages: [],
      notes: fields.initialNote.trim()
        ? [
            {
              id: makeId("note"),
              date: fields.createdDate,
              createdAt: new Date().toISOString(),
              text: fields.initialNote.trim(),
            },
          ]
        : [],
    };
    onBook(job);
    const nextRows = rows.map((row, index) =>
      index === activeIndex ? { ...row, booked: true } : row,
    );
    setRows(nextRows);
    const nextIndex = nextRows.findIndex(
      (row, index) => index > activeIndex && !row.booked,
    );
    const wrappedIndex = nextRows.findIndex((row) => !row.booked);
    if (nextIndex >= 0) setActiveIndex(nextIndex);
    else if (wrappedIndex >= 0) setActiveIndex(wrappedIndex);
    setScanState(
      nextRows.every((row) => row.booked)
        ? "All detected jobs have been individually confirmed and booked."
        : `Job #${fields.jobNumber} booked. Review the next job.`,
    );
  }

  const fieldClass = (key: keyof JobDraft) =>
    current && !cleanImportedCell(current.fields[key]) ? "missing-field" : "";
  const missingMark = (key: keyof JobDraft) =>
    current && !cleanImportedCell(current.fields[key]) ? (
      <span className="missing-mark">★ Missing</span>
    ) : null;

  return (
    <div className="modal-layer legacy-import-layer">
      <section className="modal-card legacy-import-modal" role="dialog" aria-modal="true">
        <div className="modal-header">
          <div>
            <p className="section-kicker">Settings · Special booking</p>
            <h2>OLD DATA Production Booking</h2>
            <p>
              Import every row, review missing information, and confirm each job
              before it enters production.
            </p>
          </div>
          <button className="icon-button" aria-label="Close" onClick={onClose}>
            <X />
          </button>
        </div>

        <div className="legacy-upload-bar">
          <span className="smart-import-icon">
            <FileSpreadsheet />
          </span>
          <div>
            <strong>Upload old production data</strong>
            <small>
              Recognizes both current and old headers, including Job Name → PN
              Name, Job Types → Project Type, Part # → PN, and POC → Contact.
              Each row is one job.
            </small>
            {scanState && <em>{scanState}</em>}
          </div>
          <button
            type="button"
            className="button secondary"
            onClick={() => uploadRef.current?.click()}
          >
            <Upload size={16} /> {rows.length ? "Replace upload" : "Upload photo or Excel"}
          </button>
          <BufferedInput
            ref={uploadRef}
            type="file"
            hidden
            accept=".xlsx,.xls,.csv,image/*"
            onChange={importOldData}
          />
        </div>
        <details className="excel-paste-disclosure">
          <summary>
            <span>
              <FileSpreadsheet size={16} />
              <strong>Paste table from Excel</strong>
            </span>
            <small>OLD DATA Production Booking · click to expand or collapse</small>
            <ChevronDown size={16} aria-hidden="true" />
          </summary>
          <div className="excel-paste-import old-data-paste-import">
            <div>
              <small>
                Select the headers and all job rows in Excel, press CTRL+C, then
                CTRL+V here. Job# entries beginning with 1 are reviewed first and
                Job# entries beginning with 5 are held until last.
              </small>
            </div>
            <BufferedTextarea
              aria-label="Paste Excel table for OLD DATA Production Booking"
              value={oldDataPaste}
              onChange={(event) => setOldDataPaste(event.target.value)}
              onPaste={(event) => {
                const text = event.clipboardData.getData("text/plain");
                if (!text) return;
                event.preventDefault();
                importPastedOldData(text);
              }}
              placeholder={'Customer Sub-Category / Folder\tJob #\tKSID\tPN Name\tPN#\tREV\tQTY'}
              rows={3}
            />
            <button
              type="button"
              className="button secondary small"
              onClick={() => importPastedOldData()}
              disabled={!oldDataPaste.trim()}
            >
              <FileSpreadsheet size={15} /> Import pasted jobs
            </button>
          </div>
        </details>

        {!rows.length ? (
          <div className="legacy-empty-state">
            <ImageIcon />
            <h3>One row becomes one review page</h3>
            <p>
              Repeated customer folder names are kept on every matching job.
              Missing required fields will be outlined in red.
            </p>
            <button
              className="button primary"
              onClick={() => uploadRef.current?.click()}
            >
              <Upload size={16} /> Select old data file
            </button>
          </div>
        ) : (
          <>
            <div className="legacy-review-summary">
              <span><strong>{rows.length}</strong> detected</span>
              <span className="booked"><strong>{bookedCount}</strong> booked</span>
              <span className={needsInfoCount ? "needs-info" : "ready"}>
                <strong>{needsInfoCount}</strong> need information
              </span>
            </div>

            <div className="legacy-row-strip" aria-label="Imported job review pages">
              {rows.map((row, index) => {
                const rowMissing = legacyMissingFields(row).length + (row.division ? 0 : 1);
                return (
                  <button
                    key={row.id}
                    className={`${index === activeIndex ? "active" : ""} ${row.booked ? "booked" : rowMissing ? "needs-info" : "ready"}`}
                    onClick={() => setActiveIndex(index)}
                  >
                    <small>Row {row.sourceRow}</small>
                    <strong>Job #{row.fields.jobNumber || "Missing"}</strong>
                    <em>
                      {row.buildLevel} · {row.booked ? "Booked" : rowMissing ? `${rowMissing} missing` : "Ready"}
                    </em>
                  </button>
                );
              })}
            </div>

            {current && (
              <div className={`legacy-review-page ${current.booked ? "is-booked" : ""}`}>
                <div className="legacy-page-heading">
                  <div>
                    <p className="section-kicker">Review page {activeIndex + 1} of {rows.length}</p>
                    <h3>Job #{current.fields.jobNumber || "Missing job number"}</h3>
                    <p>
                      {current.booked
                        ? "This job was confirmed and booked."
                        : missing.length || missingDivision
                          ? "Complete every red field, then confirm this booking."
                          : "All required fields are ready for your confirmation."}
                    </p>
                  </div>
                  <span className={`legacy-readiness ${current.booked ? "booked" : missing.length || missingDivision ? "needs-info" : "ready"}`}>
                    {current.booked
                      ? <><CheckCircle2 size={16} /> Booked</>
                      : missing.length || missingDivision
                        ? <><AlertTriangle size={16} /> {missing.length + (missingDivision ? 1 : 0)} missing</>
                        : <><Check size={16} /> Ready to book</>}
                  </span>
                </div>

                <fieldset
                  className={`division-picker legacy-division-picker ${missingDivision ? "missing-field" : ""}`}
                  disabled={current.booked}
                >
                  <legend>
                    Business section {missingDivision && <span className="missing-mark">★ Missing</span>}
                  </legend>
                  {(["Commercial", "Aerospace"] as Division[]).map((division) => (
                    <label key={division} className={current.division === division ? "selected" : ""}>
                      <BufferedInput
                        type="radio"
                        checked={current.division === division}
                        onChange={() => updateCurrentDivision(division)}
                      />
                      <span className={`division-icon ${division.toLowerCase()}`}>
                        {division === "Commercial" ? <Factory /> : <Gauge />}
                      </span>
                      <span><strong>{division}</strong><small>Book into {division}</small></span>
                    </label>
                  ))}
                </fieldset>

                <fieldset
                  className="legacy-mechanical-classification"
                  disabled={current.booked}
                >
                  <legend>Mechanical Assembly Classification</legend>
                  <div className="legacy-build-level-picker">
                    {(["PCBA", "CCA", "LRU"] as BuildLevel[]).map((level) => (
                      <label
                        className={
                          current.buildLevel === level ? "selected" : ""
                        }
                        key={level}
                      >
                        <BufferedInput
                          type="radio"
                          checked={current.buildLevel === level}
                          onChange={() =>
                            updateCurrentClassification({ buildLevel: level })
                          }
                        />
                        <strong>{level}</strong>
                        <small>
                          {level === "PCBA"
                            ? "Board assembly"
                            : level === "CCA"
                              ? "CCA mechanical job"
                              : "Final LRU assembly"}
                        </small>
                      </label>
                    ))}
                  </div>
                  <label>
                    Assign Project Family <span>(optional)</span>
                    <BufferedInput
                      list="old-data-family-options"
                      value={current.familyName}
                      onChange={(event) =>
                        updateCurrentClassification({
                          familyName: event.target.value,
                        })
                      }
                      placeholder="Select an existing family or type a new family name"
                    />
                    <datalist id="old-data-family-options">
                      {familySuggestions.map((family) => (
                        <option key={family} value={family} />
                      ))}
                    </datalist>
                    <small>
                      Jobs with the same family name, customer folder, and business section are linked together.
                    </small>
                  </label>
                  {current.buildLevel !== "PCBA" && (
                    <div className="old-data-linked-jobs">
                      <strong>
                        Attach existing {current.buildLevel === "CCA" ? "PCBA" : "CCA / PCBA"} jobs
                      </strong>
                      <small>
                        Only jobs in this same customer sub-category folder and
                        business section are shown.
                      </small>
                      {eligibleLinkedJobs.length ? (
                        <div>
                          {eligibleLinkedJobs.map((job) => (
                            <label key={job.id}>
                              <BufferedInput
                                type="checkbox"
                                checked={current.linkedJobIds.includes(job.id)}
                                onChange={(event) =>
                                  updateCurrentClassification({
                                    linkedJobIds: event.target.checked
                                      ? Array.from(
                                          new Set([...current.linkedJobIds, job.id]),
                                        )
                                      : current.linkedJobIds.filter(
                                          (id) => id !== job.id,
                                        ),
                                  })
                                }
                              />
                              <span>
                                <strong>
                                  {jobBuildLevel(job)} Job #{job.jobNumber}
                                </strong>
                                <small>
                                  {job.ksid || "No KSID"} · {job.pnName || job.pn}
                                </small>
                              </span>
                            </label>
                          ))}
                        </div>
                      ) : (
                        <em>
                          Book the matching PCBA/CCA jobs in this customer folder
                          first, then return to this mechanical job.
                        </em>
                      )}
                    </div>
                  )}
                </fieldset>

                <div className="job-form-grid legacy-job-grid">
                  <label className={`wide ${fieldClass("customer")}`}>
                    Customer Sub-Category / Folder {missingMark("customer")}
                    <BufferedInput
                      disabled={current.booked}
                      list="old-data-customer-options"
                      value={current.fields.customer}
                      onChange={(event) => updateCurrentField("customer", event.target.value)}
                      placeholder="Select an existing folder or type a new one"
                    />
                    <datalist id="old-data-customer-options">
                      {customerSuggestions.map((customer) => (
                        <option key={customer} value={customer} />
                      ))}
                    </datalist>
                  </label>
                  <label className={fieldClass("jobNumber")}>
                    Job # {missingMark("jobNumber")}
                    <BufferedInput disabled={current.booked} value={current.fields.jobNumber} onChange={(event) => updateCurrentField("jobNumber", event.target.value)} />
                  </label>
                  <label className={fieldClass("ksid")}>
                    KSID {missingMark("ksid")}
                    <BufferedInput disabled={current.booked} value={current.fields.ksid} onChange={(event) => updateCurrentField("ksid", event.target.value)} onBlur={applyCurrentKsid} />
                  </label>
                  <label className={fieldClass("pnName")}>
                    PN Name {missingMark("pnName")}
                    <BufferedInput disabled={current.booked} value={current.fields.pnName} onChange={(event) => updateCurrentField("pnName", event.target.value)} />
                  </label>
                  <label className={fieldClass("pn")}>
                    PN {missingMark("pn")}
                    <BufferedInput disabled={current.booked} value={current.fields.pn} onChange={(event) => updateCurrentField("pn", event.target.value)} />
                  </label>
                  <label className={fieldClass("rev")}>
                    Rev {missingMark("rev")}
                    <BufferedInput disabled={current.booked} value={current.fields.rev} onChange={(event) => updateCurrentField("rev", event.target.value)} />
                  </label>
                  <label className={fieldClass("quantity")}>
                    QTY {missingMark("quantity")}
                    <BufferedInput disabled={current.booked} inputMode="numeric" value={current.fields.quantity} onChange={(event) => updateCurrentField("quantity", event.target.value)} />
                  </label>
                  <label className={fieldClass("projectType")}>
                    Project Type {missingMark("projectType")}
                    <select disabled={current.booked} value={current.fields.projectType} onChange={(event) => updateCurrentField("projectType", event.target.value as ProjectType)}>
                      <option value="">Select…</option>
                      {projectTypes.map((item) => <option key={item}>{item}</option>)}
                    </select>
                  </label>
                  <label className={fieldClass("contact")}>
                    Contact {missingMark("contact")}
                    <BufferedInput disabled={current.booked} value={current.fields.contact} onChange={(event) => updateCurrentField("contact", event.target.value)} />
                  </label>
                  <label>
                    Customer Due Date
                    <BufferedInput disabled={current.booked} type="date" value={current.fields.customerDueDate} onChange={(event) => updateCurrentField("customerDueDate", event.target.value)} />
                  </label>
                  <label>
                    PO# <span>(optional)</span>
                    <BufferedInput disabled={current.booked} value={current.fields.poNumber} onChange={(event) => updateCurrentField("poNumber", event.target.value)} />
                  </label>
                  <label>
                    Quote# <span>(optional)</span>
                    <BufferedInput disabled={current.booked} value={current.fields.quoteNumber} onChange={(event) => updateCurrentField("quoteNumber", event.target.value)} />
                  </label>
                  <label className={fieldClass("status")}>
                    Status {missingMark("status")}
                    <select disabled={current.booked} value={current.fields.status} onChange={(event) => updateCurrentField("status", event.target.value as JobStatus)}>
                      <option value="">Select…</option>
                      {jobStatuses.map((item) => <option key={item}>{item}</option>)}
                    </select>
                  </label>
                  <label className={fieldClass("createdDate")}>
                    Project Creation Date {missingMark("createdDate")}
                    <BufferedInput disabled={current.booked} type="date" value={current.fields.createdDate} onChange={(event) => updateCurrentField("createdDate", event.target.value)} />
                  </label>
                  <label className={fieldClass("fabricationTurnDays")}>
                    Fabrication Turn Time {missingMark("fabricationTurnDays")}
                    <BufferedInput disabled={current.booked} type="number" min="0" value={current.fields.fabricationTurnDays} onChange={(event) => updateCurrentField("fabricationTurnDays", event.target.value)} />
                  </label>
                  <label className={fieldClass("assemblyTurnDays")}>
                    Assembly Turn Time {missingMark("assemblyTurnDays")}
                    <BufferedInput disabled={current.booked} type="number" min="0" value={current.fields.assemblyTurnDays} onChange={(event) => updateCurrentField("assemblyTurnDays", event.target.value)} />
                  </label>
                  <label className={fieldClass("smtDays")}>
                    SMT Turn Time {missingMark("smtDays")}
                    <BufferedInput disabled={current.booked} type="number" min="1" value={current.fields.smtDays} onChange={(event) => updateCurrentField("smtDays", event.target.value)} />
                  </label>
                  <label className="wide">
                    Initial Note <span>(optional)</span>
                    <BufferedInput disabled={current.booked} value={current.fields.initialNote} onChange={(event) => updateCurrentField("initialNote", event.target.value)} />
                  </label>
                </div>
              </div>
            )}

            <div className="legacy-review-actions">
              {blockedByPendingPcba && (
                <p className="legacy-booking-order-warning">
                  Book all Job# entries not beginning with 5 before booking this
                  final Job# group. Job# entries beginning with 1 remain first.
                </p>
              )}
              <button className="button secondary" onClick={() => goTo(-1)}>
                <ChevronLeft size={17} /> Previous job
              </button>
              <span><strong>{activeIndex + 1}</strong> / {rows.length}</span>
              <button className="button secondary" onClick={() => goTo(1)}>
                Next job <ChevronRight size={17} />
              </button>
              <button
                className="button primary confirm-legacy-job"
                disabled={Boolean(current?.booked) || blockedByPendingPcba}
                onClick={confirmBooking}
              >
                {current?.booked ? <><CheckCircle2 size={17} /> Job booked</> : <><Check size={17} /> Confirm & book this job</>}
              </button>
            </div>
          </>
        )}
      </section>
    </div>
  );
}

function NewJobModal({
  onClose,
  onCreate,
  recipes,
  jobs,
  ksidProfiles,
}: {
  onClose: () => void;
  onCreate: (job: Job | Job[]) => void;
  recipes: AssemblyRecipe[];
  jobs: Job[];
  ksidProfiles: KsidProfile[];
}) {
  const [division, setDivision] = useState<Division>("Commercial");
  const [divisionMissing, setDivisionMissing] = useState(false);
  const [polymerics, setPolymerics] = useState(false);
  const [externalTesting, setExternalTesting] = useState(false);
  const [faiReport, setFaiReport] = useState(false);
  const [otherProcess, setOtherProcess] = useState(false);
  const [selectedPoly, setSelectedPoly] = useState<PolymericsOption[]>([]);
  const [scanState, setScanState] = useState("");
  const [missingFields, setMissingFields] = useState<Set<keyof JobDraft>>(
    new Set(),
  );
  const uploadRef = useRef<HTMLInputElement>(null);
  const [projectPaste, setProjectPaste] = useState("");
  const [fields, setFields] = useState<JobDraft>({
    customer: "",
    jobNumber: "",
    ksid: "",
    pnName: "",
    pn: "",
    rev: "",
    quantity: "",
    projectType: "New",
    contact: "",
    customerDueDate: "",
    poNumber: "",
    quoteNumber: "",
    status: "Waiting on Parts",
    createdDate: chicagoDateKey(),
    fabricationTurnDays: "",
    assemblyTurnDays: "",
    polymericsTurnDays: "",
    externalTestingTurnDays: "",
    smtDays: "2",
    otherSpecialProcess: "",
    otherSpecialProcessTurnDays: "",
    faiReportTurnDays: "",
    initialNote: "",
  });
  const [additionalPcbas, setAdditionalPcbas] = useState<LinkedBuildDraft[]>([]);
  const [includeMechanicalAssembly, setIncludeMechanicalAssembly] = useState(false);
  const [ccaBuilds, setCcaBuilds] = useState<LinkedBuildDraft[]>([]);
  const [includeLru, setIncludeLru] = useState(false);
  const [lruBuild, setLruBuild] = useState<LinkedBuildDraft | null>(null);
  const [mechanicalBuild, setMechanicalBuild] = useState(false);
  const [mechanicalLevel, setMechanicalLevel] = useState<"CCA" | "LRU">("CCA");
  const [mechanicalRecipeId, setMechanicalRecipeId] = useState("");
  const [linkedJobIds, setLinkedJobIds] = useState<string[]>([]);
  const [presetJobDrafts, setPresetJobDrafts] = useState<LinkedBuildDraft[]>([]);
  const [presetReviewIndex, setPresetReviewIndex] = useState(0);
  const customerSuggestions = useMemo(
    () =>
      [...new Set(
        jobs
          .filter((job) => job.division === division)
          .map((job) => job.customer.trim())
          .filter(Boolean),
      )].sort((a, b) => a.localeCompare(b)),
    [jobs, division],
  );

  const partKit = fields.projectType === "Part Kit";
  const eligibleLinkedJobs = jobs.filter((job) => {
    if (isPartKit(job)) return false;
    const level = jobBuildLevel(job);
    const validInputLevel =
      mechanicalLevel === "CCA"
        ? level === "PCBA"
        : level === "CCA" || level === "PCBA";
    return (
      validInputLevel &&
      job.division === division &&
      job.customer.trim().toLowerCase() === fields.customer.trim().toLowerCase()
    );
  });

  const specialTurnDays =
    (polymerics ? Number(fields.polymericsTurnDays || 0) : 0) +
    (externalTesting ? Number(fields.externalTestingTurnDays || 0) : 0) +
    (otherProcess ? Number(fields.otherSpecialProcessTurnDays || 0) : 0) +
    (faiReport ? Number(fields.faiReportTurnDays || 0) : 0);
  const totalTurnDays = partKit ? 0 : mechanicalBuild
    ? Number(fields.assemblyTurnDays || 0)
    : Number(fields.fabricationTurnDays || 0) +
      Number(fields.assemblyTurnDays || 0) +
      specialTurnDays;
  const calculatedDueDate = partKit ? fields.customerDueDate : fields.createdDate
    ? addBusinessDays(fields.createdDate, totalTurnDays)
    : "";

  function setField<Key extends keyof JobDraft>(
    key: Key,
    value: JobDraft[Key],
  ) {
    if (key === "projectType" && value === "Part Kit") {
      setMechanicalBuild(false); setLinkedJobIds([]); setMechanicalRecipeId("");
      setFields(current => ({...current, status:"Waiting on Parts", projectType:"Part Kit"}));
    }
    setFields((current) => ({ ...current, [key]: value }));
    setMissingFields((current) => {
      if (!current.has(key) || !String(value).trim()) return current;
      const updated = new Set(current);
      updated.delete(key);
      return updated;
    });
  }

  function updatePrimaryKsid(value: string) {
    const profile = ksidProfileFor(value, ksidProfiles);
    setField("ksid", value);
    if (!value.trim()) {
      setFields((current) => ({
        ...current,
        ksid: "",
        customer: "",
        pnName: "",
        pn: "",
        rev: "",
        contact: "",
      }));
      setScanState("KSID cleared. The previously auto-filled project fields were cleared.");
      return;
    }
    if (!profile) return;
    setDivision(profile.division);
    setDivisionMissing(false);
    setFields((current) => ({
      ...current,
      ksid: value,
      customer: profile.customer,
      pnName: profile.pnName,
      pn: profile.pn,
      rev: profile.rev,
      contact: profile.contact,
    }));
    setScanState(
      `KSID matched. PN details and the most recent ${profile.division} customer folder were filled in; every field remains editable.`,
    );
  }

  function applyMechanicalPreset(recipe: AssemblyRecipe) {
    const generated: LinkedBuildDraft[] = [];
    const generatedByKey = new Map<string, LinkedBuildDraft>();
    const topQuantity = Math.max(1, Number(fields.quantity) || 1);
    const inherited: JobDraft = {
      ...fields,
      customer: recipe.customer,
      contact: recipe.contact,
      customerDueDate: "",
      poNumber: "",
      quoteNumber: "",
      createdDate: chicagoDateKey(),
    };

    function addPresetJob(
      level: BuildLevel,
      requirement: Pick<
        AssemblyRequirement,
        "ksid" | "pnName" | "pn" | "rev"
      >,
      matchedRecipe?: AssemblyRecipe,
      quantityMultiplier = 1,
    ) {
      const profile = ksidProfileFor(requirement.ksid, ksidProfiles);
      const ksid = requirement.ksid || matchedRecipe?.outputKsid || profile?.ksid || "";
      const pn = requirement.pn || matchedRecipe?.outputPn || profile?.pn || "";
      const rev =
        requirement.rev || matchedRecipe?.outputRev || profile?.rev || "";
      const key = `${level}|${normalizeKsid(ksid) || pn.trim().toLowerCase()}|${rev
        .trim()
        .toLowerCase()}`;
      let draft = generatedByKey.get(key);
      if (draft) {
        draft.quantityMultiplier += quantityMultiplier;
        draft.fields.quantity = String(
          topQuantity * draft.quantityMultiplier,
        );
      } else {
        draft = linkedBuildDraft(level, inherited);
        draft.recipeId = matchedRecipe?.id ?? "";
        draft.quantityMultiplier = quantityMultiplier;
        draft.fields = {
          ...draft.fields,
          customer: recipe.customer,
          jobNumber: "",
          ksid,
          pnName:
            requirement.pnName ||
            matchedRecipe?.pnName ||
            profile?.pnName ||
            pn,
          pn,
          rev,
          quantity: String(topQuantity * quantityMultiplier),
          projectType: level === "PCBA" ? "New" : "Assembly Only",
          contact: recipe.contact,
          poNumber: "",
          quoteNumber: "",
          status:
            level === "PCBA"
              ? "Waiting on Parts"
              : level === "CCA"
                ? "Waiting for PCBAs"
                : "Waiting for CCAs",
          fabricationTurnDays: "0",
          assemblyTurnDays:
            level === "PCBA"
              ? "0"
              : String(defaultMechanicalAssemblyDays(level)),
          smtDays: "1",
        };
        generatedByKey.set(key, draft);
        generated.push(draft);
      }

      matchedRecipe?.requirements.forEach((child) => {
        const childRecipe = recipes.find(
          (candidate) =>
            candidate.outputLevel === child.inputLevel &&
            ((child.ksid &&
              normalizeKsid(candidate.outputKsid) ===
                normalizeKsid(child.ksid)) ||
              (!child.ksid &&
                candidate.outputPn.trim().toLowerCase() ===
                  child.pn.trim().toLowerCase() &&
                (!child.rev ||
                  candidate.outputRev.trim().toLowerCase() ===
                    child.rev.trim().toLowerCase()))),
        );
        addPresetJob(
          child.inputLevel,
          child,
          childRecipe,
          quantityMultiplier *
            Math.max(1, Number(child.quantityPerAssembly) || 1),
        );
      });
    }

    addPresetJob(
      recipe.outputLevel,
      {
        ksid: recipe.outputKsid,
        pnName: recipe.pnName,
        pn: recipe.outputPn,
        rev: recipe.outputRev,
      },
      recipe,
      1,
    );

    setPresetJobDrafts(generated);
    setPresetReviewIndex(0);
    setMechanicalBuild(false);
    setAdditionalPcbas([]);
    setIncludeMechanicalAssembly(false);
    setCcaBuilds([]);
    setIncludeLru(false);
    setLruBuild(null);
    setMechanicalLevel(recipe.outputLevel);
    setMechanicalRecipeId(recipe.id);
    setDivision(recipe.division);
    setDivisionMissing(false);
    setFields((current) => ({
      ...current,
      customer: recipe.customer,
      ksid: recipe.outputKsid,
      pnName: recipe.pnName,
      pn: recipe.outputPn,
      rev: recipe.outputRev,
      quantity: String(topQuantity),
      projectType: "Assembly Only",
      contact: recipe.contact,
      status:
        recipe.outputLevel === "CCA" ? "Waiting for PCBAs" : "Waiting for CCAs",
      createdDate: chicagoDateKey(),
      fabricationTurnDays: "0",
      assemblyTurnDays: String(defaultMechanicalAssemblyDays(recipe.outputLevel)),
      smtDays: "1",
    }));
    setLinkedJobIds([]);
    setScanState(
      `${recipe.name} generated ${generated.length} separate editable job entr${
        generated.length === 1 ? "y" : "ies"
      }. Quantities were calculated for QTY ${topQuantity} ${recipe.outputLevel}; every field remains editable.`,
    );
  }

  function updatePresetDraft(id: string, change: Partial<JobDraft>) {
    setPresetJobDrafts((current) => {
      const source = current.find((draft) => draft.id === id);
      const isTopAssembly = current[0]?.id === id;
      const sharedCustomer =
        isTopAssembly && typeof change.customer === "string"
          ? change.customer
          : null;
      const sharedContact =
        typeof change.contact === "string" ? change.contact : null;
      const topQuantityChanged =
        isTopAssembly && typeof change.quantity === "string";
      const topQuantityText =
        typeof change.quantity === "string" ? change.quantity : "";
      const topQuantity = topQuantityChanged
        ? Math.max(0, Number(topQuantityText) || 0)
        : 0;
      return current.map((draft) => ({
        ...draft,
        fields: {
          ...draft.fields,
          ...(topQuantityChanged
            ? {
                quantity: topQuantityText.trim()
                  ? String(topQuantity * draft.quantityMultiplier)
                  : "",
              }
            : {}),
          ...(draft.id === id ? change : {}),
          ...(sharedCustomer !== null ? { customer: sharedCustomer } : {}),
          ...(sharedContact !== null ? { contact: sharedContact } : {}),
          ...(isTopAssembly &&
          typeof change.poNumber === "string" &&
          (draft.fields.poNumber === "" ||
            draft.fields.poNumber === source?.fields.poNumber)
            ? { poNumber: change.poNumber }
            : {}),
          ...(isTopAssembly &&
          typeof change.quoteNumber === "string" &&
          (draft.fields.quoteNumber === "" ||
            draft.fields.quoteNumber === source?.fields.quoteNumber)
            ? { quoteNumber: change.quoteNumber }
            : {}),
        },
      }));
    });
  }

  function applyPresetDraftKsid(id: string, value: string) {
    const profile = ksidProfileFor(value, ksidProfiles);
    updatePresetDraft(id, {
      ksid: value,
      ...(profile
        ? {
            pnName: profile.pnName,
            pn: profile.pn,
            rev: profile.rev,
          }
        : !value.trim()
          ? { pnName: "", pn: "", rev: "" }
          : {}),
    });
    if (profile) {
      setScanState(
        "KSID matched. PN Name, PN#, and Rev were filled in and remain editable.",
      );
    }
  }

  function applyParsedFields(
    parsed: Partial<JobDraft> & {
      division?: Division;
      polymerics?: boolean;
      externalTesting?: boolean;
      faiReport?: boolean;
      otherProcess?: boolean;
    },
  ) {
    const profile = ksidProfileFor(parsed.ksid ?? "", ksidProfiles);
    const parsedWithDefaults = {
      ...(profile
        ? {
            division: profile.division,
            customer: profile.customer,
            pnName: profile.pnName,
            pn: profile.pn,
            rev: profile.rev,
            contact: profile.contact,
          }
        : {}),
      ...parsed,
      status: parsed.status || "Waiting on Parts",
      createdDate: parsed.createdDate || chicagoDateKey(),
    } satisfies typeof parsed;
    const required = [...requiredDraftFields];
    if (parsedWithDefaults.polymerics) required.push("polymericsTurnDays");
    if (parsedWithDefaults.externalTesting) required.push("externalTestingTurnDays");
    if (parsedWithDefaults.otherProcess)
      required.push("otherSpecialProcess", "otherSpecialProcessTurnDays");
    setMissingFields(
      new Set(
        required.filter(
          (key) => !String(parsedWithDefaults[key] ?? "").trim(),
        ),
      ),
    );
    setDivisionMissing(!parsedWithDefaults.division);
    if (parsedWithDefaults.division) setDivision(parsedWithDefaults.division);
    if (parsedWithDefaults.polymerics !== undefined)
      setPolymerics(parsedWithDefaults.polymerics);
    if (parsedWithDefaults.externalTesting !== undefined)
      setExternalTesting(parsedWithDefaults.externalTesting);
    if (parsedWithDefaults.faiReport !== undefined)
      setFaiReport(parsedWithDefaults.faiReport);
    if (parsedWithDefaults.otherProcess !== undefined)
      setOtherProcess(parsedWithDefaults.otherProcess);
    setFields(
      (current) =>
        ({
          ...current,
          ...Object.fromEntries(
            Object.entries(parsedWithDefaults).filter(
              ([key]) =>
                ![
                  "division",
                  "polymerics",
                  "externalTesting",
                  "faiReport",
                  "otherProcess",
                ].includes(key),
            ),
          ),
        }) as JobDraft,
    );
  }

  async function importProject(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    const isScreenshot = file.type.startsWith("image/");
    setScanState(
      isScreenshot
        ? "Scanning screenshot on this device…"
        : "Reading spreadsheet…",
    );
    try {
      let parsed: Partial<JobDraft> & {
        division?: Division;
        polymerics?: boolean;
        externalTesting?: boolean;
        faiReport?: boolean;
        otherProcess?: boolean;
      } = {};
      if (isScreenshot) {
        const result = await recognizeScreenshotData(file, undefined, true);
        const text = result.text;
        const sparseText = result.sparseText || "";
        const bookingScreen = parseKryptonBookingScreenshot(
          result.sparseTsv || result.tsv,
          `${text}\n${sparseText}`,
          result.bookingZones,
        );
        const tableRow =
          parseLegacyRowsFromTsv(result.tsv)[0]?.fields ??
          parseProjectOcrTable(text);
        const labeled = parseBookingScreenshotLabels(text);
        const projectNameRow = parseBookingProjectName(text);
        const projectType = extractOcrValue(text, [
          "Project Type",
          "Job Type",
          "Job Types",
          "Type",
        ]);
        const status = extractOcrValue(text, ["Status"]);
        const genericParsed = {
          division: /aerospace/i.test(text)
            ? "Aerospace"
            : /commercial/i.test(text)
              ? "Commercial"
              : undefined,
          customer: extractOcrValue(text, [
            "Customer Sub-Category",
            "Customer",
            "Customer Name",
          ]),
          jobNumber:
            extractOcrValue(text, ["Job #", "Job Number", "Job No"]) ||
            labeled.jobNumber ||
            tableRow.jobNumber,
          ksid: cleanImportedKsid(
            extractOcrValue(text, ["KSID"]) || labeled.ksid || tableRow.ksid,
          ),
          // Booking screenshots are tables. Prefer the position-aware row for
          // PN fields, then use labeled text as a fallback. A bare wrapped
          // header such as "PN Name" must never cause the next header line to
          // be imported as the value.
          pnName: firstPlausibleOcrValue(
            [
              tableRow.pnName,
              projectNameRow.pnName,
              labeled.pnName,
              extractOcrValue(text, ["PN Name", "Part Name", "Job Name"]),
            ],
            plausiblePnName,
          ),
          pn: firstPlausibleOcrValue(
            [
              tableRow.pn,
              projectNameRow.pn,
              labeled.pn,
              extractOcrValue(text, ["Part Number", "Part #", "PN"]),
            ],
            plausiblePn,
          ),
          rev: firstPlausibleOcrValue(
            [
              tableRow.rev,
              projectNameRow.rev,
              labeled.rev,
              extractOcrValue(text, ["Revision", "Rev"]),
            ],
            plausibleRev,
          ),
          quantity:
            extractOcrValue(text, ["QTY", "Quantity"]) ||
            labeled.quantity ||
            tableRow.quantity,
          projectType:
            projectTypes.find(
              (item) => item.toLowerCase() === projectType.toLowerCase(),
            ) ?? tableRow.projectType ?? "",
          contact:
            extractOcrValue(text, ["Contact", "POC", "Point of Contact"]) ||
            tableRow.contact,
          customerDueDate: normalizeUploadedDate(
            extractOcrValue(text, [
              "Customer Due Date",
              "Scheduled Ship Date",
              "Schedule Ship Date",
              "Scheduled Ship",
              "Due Date",
            ]) ||
              labeled.customerDueDate ||
              tableRow.customerDueDate,
          ),
          poNumber:
            extractOcrValue(text, ["PO#", "PO Number", "PO No", "PO"]) ||
            labeled.poNumber,
          quoteNumber:
            extractOcrValue(text, ["Quote Number", "Quote#", "Quote"]) ||
            labeled.quoteNumber ||
            tableRow.quoteNumber,
          status:
            jobStatuses.find(
              (item) => item.toLowerCase() === status.toLowerCase(),
            ) ?? tableRow.status ?? "",
          createdDate: normalizeUploadedDate(
            extractOcrValue(text, ["Project Creation Date", "Creation Date"]),
          ),
          fabricationTurnDays:
            extractOcrValue(text, [
              "Fabrication Turn Time",
              "Fab Turn Time",
            ]).match(/\d+/)?.[0] ?? "",
          assemblyTurnDays:
            extractOcrValue(text, ["Assembly Turn Time"]).match(/\d+/)?.[0] ??
            "",
          polymericsTurnDays:
            extractOcrValue(text, ["Polymerics Turn Time"]).match(/\d+/)?.[0] ??
            "",
          externalTestingTurnDays:
            extractOcrValue(text, ["External Testing Turn Time"]).match(
              /\d+/,
            )?.[0] ?? "",
          smtDays:
            extractOcrValue(text, ["SMT Turn Time", "SMT Days"]).match(
              /\d+/,
            )?.[0] ?? "",
          polymerics: /polymerics/i.test(text),
          externalTesting: /external testing/i.test(text),
          faiReport: /\bfai\s*report\b/i.test(text),
          otherProcess: /\bother(?:s)?\s*[:#-]/i.test(text),
          otherSpecialProcess: extractOcrValue(text, ["Others", "Other"]),
          otherSpecialProcessTurnDays:
            extractOcrValue(text, [
              "Other Turn Time",
              "Others Turn Time",
            ]).match(/\d+/)?.[0] ?? "",
        };
        parsed = {
          ...genericParsed,
          ...Object.fromEntries(
            Object.entries(bookingScreen).filter(
              ([, value]) => value !== undefined && String(value).trim(),
            ),
          ),
        };
      } else {
        const workbook = XLSX.read(await file.arrayBuffer(), {
          type: "array",
          cellDates: true,
        });
        const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(
          workbook.Sheets[workbook.SheetNames[0]],
          { defval: "" },
        );
        parsed = projectDraftFromRecord(rows[0] ?? {});
      }
      applyParsedFields(parsed);
      const populatedCount = Object.values(parsed).filter(
        (value) => value !== undefined && String(value).trim(),
      ).length;
      setScanState(
        `${isScreenshot ? "Screenshot" : "Upload"} read and ${populatedCount} field${populatedCount === 1 ? "" : "s"} auto-filled. Review every value, then create the job.`,
      );
    } catch {
      setScanState(
        "The upload could not be read. You can complete the red fields manually.",
      );
      setMissingFields(new Set(requiredDraftFields));
      setDivisionMissing(true);
    }
    event.target.value = "";
  }

  function importPastedProject(text = projectPaste) {
    try {
      const records = clipboardTableRecords(text);
      if (!records.length) {
        setScanState("No Excel rows were detected in the pasted table.");
        return;
      }
      applyParsedFields(projectDraftFromRecord(records[0]));
      setProjectPaste(text);
      setScanState(
        records.length === 1
          ? "Excel row pasted. Review the auto-filled project fields."
          : `${records.length} Excel rows detected. The first row filled this New Project form; use OLD DATA Production Booking for a multi-job batch.`,
      );
    } catch {
      setScanState(
        "The pasted table could not be read. Include the Excel header row and try again.",
      );
    }
  }

  function submit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (presetJobDrafts.length) {
      const requiredPresetFields: (keyof JobDraft)[] = [
        "customer",
        "jobNumber",
        "ksid",
        "pnName",
        "pn",
        "rev",
        "quantity",
        "contact",
      ];
      const incompleteIndex = presetJobDrafts.findIndex((draft) =>
        requiredPresetFields.some(
          (key) => !String(draft.fields[key] ?? "").trim(),
        ),
      );
      if (incompleteIndex >= 0) {
        setPresetReviewIndex(incompleteIndex);
        setScanState(
          `Complete the required fields for preset job ${
            incompleteIndex + 1
          } of ${presetJobDrafts.length}.`,
        );
        return;
      }
      const familyId = makeId("project-family");
      const linkedIds = presetJobDrafts.map(() => makeId("job"));
      const presetJobs = presetJobDrafts.map((draft, index): Job => {
        const draftFields = draft.fields;
        const recipe = recipes.find((item) => item.id === draft.recipeId);
        const assemblyDays = Number(draftFields.assemblyTurnDays) || 0;
        const fabricationDays =
          draft.level === "PCBA"
            ? Number(draftFields.fabricationTurnDays) || 0
            : 0;
        return normalizeJob({
          id: linkedIds[index],
          entryMethod: "new-project",
          buildLevel: draft.level,
          familyId,
          projectFamilyName:
            recipes.find((item) => item.id === mechanicalRecipeId)?.name ?? "",
          linkedJobIds: linkedIds.filter((_, linkedIndex) => linkedIndex !== index),
          assemblyRecipeId: recipe?.id ?? "",
          assemblyRequirements:
            recipe?.requirements.map((item) => ({
              ...item,
              id: makeId("job-requirement"),
            })) ?? [],
          division,
          customer: draftFields.customer,
          jobNumber: draftFields.jobNumber,
          ksid: draftFields.ksid,
          pnName: draftFields.pnName,
          pn: draftFields.pn,
          rev: draftFields.rev,
          quantity: draftFields.quantity,
          projectType:
            (draftFields.projectType as ProjectType) ||
            (draft.level === "PCBA" ? "New" : "Assembly Only"),
          contact: draftFields.contact,
          dueDate: addBusinessDays(
            draftFields.createdDate || chicagoDateKey(),
            fabricationDays + assemblyDays,
          ),
          customerDueDate: draftFields.customerDueDate,
          poNumber: draftFields.poNumber,
          quoteNumber: draftFields.quoteNumber,
          status:
            (draftFields.status as JobStatus) ||
            (draft.level === "PCBA"
              ? "Waiting on Parts"
              : draft.level === "CCA"
                ? "Waiting for PCBAs"
                : "Waiting for CCAs"),
          specialProcesses: [],
          otherSpecialProcess: "",
          otherSpecialProcessTurnDays: 0,
          polymericsOptions: [],
          createdDate: draftFields.createdDate || chicagoDateKey(),
          fabricationDockDate: "",
          pcbDockDate: "",
          pcbArrived: false,
          fabricationTurnDays: fabricationDays,
          assemblyTurnDays: assemblyDays,
          polymericsTurnDays: 0,
          externalTestingTurnDays: 0,
          allPartsReceivedDate: "",
          noShortageList: false,
          acceptedPartials: false,
          partialDeliveries: [],
          smtDays:
            draft.level === "PCBA"
              ? Math.max(1, Number(draftFields.smtDays) || 1)
              : 0,
          workflowCompleted: ["project-creation"],
          completedQuantity: 0,
          quantityReleases: [],
          mechanicalShipments: [],
          shortages: [],
          notes: [],
        });
      });
      onCreate(presetJobs);
      return;
    }
    const required = requiredDraftFields.filter(
      (key) => partKit ? !["fabricationTurnDays", "assemblyTurnDays", "smtDays"].includes(key) : !mechanicalBuild || !["fabricationTurnDays", "smtDays"].includes(key),
    );
    if (!partKit && polymerics) required.push("polymericsTurnDays");
    if (!partKit && externalTesting) required.push("externalTestingTurnDays");
    if (!partKit && otherProcess)
      required.push("otherSpecialProcess", "otherSpecialProcessTurnDays");
    const missing = required.filter((key) => !String(fields[key]).trim());
    if (missing.length || divisionMissing) {
      setMissingFields(new Set(missing));
      setScanState(
        "Complete the red required fields before creating this job.",
      );
      return;
    }
    if (partKit) {
      const id = makeId("job");
      onCreate(normalizeJob({id, entryMethod:"new-project", buildLevel:"PCBA", familyId:id, division, customer:fields.customer, jobNumber:fields.jobNumber, ksid:fields.ksid, pnName:fields.pnName, pn:fields.pn, rev:fields.rev, quantity:fields.quantity, projectType:"Part Kit", contact:fields.contact, dueDate:fields.customerDueDate, customerDueDate:fields.customerDueDate, poNumber:fields.poNumber, quoteNumber:fields.quoteNumber, status:"Waiting on Parts", specialProcesses:[], otherSpecialProcess:"", otherSpecialProcessTurnDays:0, faiReportTurnDays:0, polymericsOptions:[], createdDate:fields.createdDate, fabricationDockDate:"", pcbDockDate:"", pcbArrived:false, fabricationTurnDays:0, assemblyTurnDays:0, polymericsTurnDays:0, externalTestingTurnDays:0, allPartsReceivedDate:"", noShortageList:false, acceptedPartials:false, partialDeliveries:[], smtDays:0, workflowCompleted:["project-creation"], shortages:[], notes:fields.initialNote ? [{id:makeId("note"), date:fields.createdDate, createdAt:new Date().toISOString(), text:fields.initialNote}] : []}));
      return;
    }
    if (mechanicalBuild) {
      if (!linkedJobIds.length) {
        setScanState(
          `Select at least one eligible ${mechanicalLevel === "CCA" ? "PCBA" : "CCA or PCBA"} job from this customer folder.`,
        );
        return;
      }
      const linked = jobs.filter((job) => linkedJobIds.includes(job.id));
      const selectedRecipe = recipes.find(
        (recipe) => recipe.id === mechanicalRecipeId,
      );
      const requirementMap = new Map<string, AssemblyRequirement>();
      selectedRecipe?.requirements.forEach((requirement) => {
        const key = `${requirement.inputLevel}|${requirement.pn.trim().toLowerCase()}|${requirement.rev.trim().toLowerCase()}`;
        requirementMap.set(key, {
          ...requirement,
          id: makeId("job-requirement"),
        });
      });
      linked.forEach((linkedJob) => {
        const inputLevel = jobBuildLevel(linkedJob) as Exclude<BuildLevel, "LRU">;
        const key = `${inputLevel}|${linkedJob.pn.trim().toLowerCase()}|${linkedJob.rev.trim().toLowerCase()}`;
        if (!requirementMap.has(key)) {
          requirementMap.set(key, {
            id: makeId("job-requirement"),
            inputLevel,
            ksid: linkedJob.ksid,
            pnName: linkedJob.pnName,
            pn: linkedJob.pn,
            rev: linkedJob.rev,
            quantityPerAssembly: 1,
          });
        }
      });
      const assemblyRequirements = Array.from(requirementMap.values());
      const readyDate = linked
        .flatMap((job) => job.quantityReleases ?? [])
        .map((release) => release.date)
        .filter(Boolean)
        .sort()
        .at(-1) ?? fields.createdDate;
      const job: Job = normalizeJob({
        id: makeId("job"),
        entryMethod: "new-project",
        buildLevel: mechanicalLevel,
        familyId: makeId("mechanical-link"),
        linkedJobIds,
        assemblyRecipeId: selectedRecipe?.id ?? "",
        assemblyRequirements,
        division,
        customer: fields.customer,
        jobNumber: fields.jobNumber,
        ksid: fields.ksid,
        pnName: fields.pnName,
        pn: fields.pn,
        rev: fields.rev,
        quantity: fields.quantity,
        projectType: "Assembly Only",
        contact: fields.contact,
        dueDate: addBusinessDays(readyDate, Number(fields.assemblyTurnDays) || 0),
        customerDueDate: fields.customerDueDate,
        poNumber: fields.poNumber,
        quoteNumber: fields.quoteNumber,
        status: mechanicalLevel === "CCA" ? "Waiting for PCBAs" : "Waiting for CCAs",
        specialProcesses: [],
        otherSpecialProcess: "",
        otherSpecialProcessTurnDays: 0,
        polymericsOptions: [],
        createdDate: fields.createdDate,
        fabricationDockDate: "",
        pcbDockDate: "",
        pcbArrived: false,
        fabricationTurnDays: 0,
        assemblyTurnDays: Number(fields.assemblyTurnDays) || 0,
        polymericsTurnDays: 0,
        externalTestingTurnDays: 0,
        allPartsReceivedDate: "",
        noShortageList: false,
        acceptedPartials: false,
        partialDeliveries: [],
        smtDays: 0,
        workflowCompleted: ["project-creation"],
        completedQuantity: 0,
        quantityReleases: [],
        mechanicalShipments: [],
        shortages: [],
        notes: fields.initialNote ? [{ id: makeId("note"), date: fields.createdDate, createdAt: new Date().toISOString(), text: fields.initialNote }] : [],
      });
      onCreate(job);
      return;
    }
    const linkedDrafts = [
      ...additionalPcbas,
      ...(includeMechanicalAssembly ? ccaBuilds : []),
      ...(includeMechanicalAssembly && includeLru && lruBuild ? [lruBuild] : []),
    ];
    const linkedRequired: (keyof JobDraft)[] = [
      "customer",
      "jobNumber",
      "ksid",
      "pnName",
      "pn",
      "rev",
      "quantity",
      "contact",
      "status",
      "createdDate",
      "assemblyTurnDays",
    ];
    const incompleteLinked = linkedDrafts.some((draft) =>
      linkedRequired.some((key) => !String(draft.fields[key]).trim()),
    );
    const missingConfiguration = linkedDrafts.some(
      (draft) => draft.level !== "PCBA" && !draft.recipeId,
    );
    if (
      incompleteLinked ||
      missingConfiguration ||
      (includeMechanicalAssembly && !ccaBuilds.length) ||
      (includeLru && !lruBuild)
    ) {
      setScanState(
        "Complete the required fields and choose a configuration for every optional CCA and LRU build.",
      );
      return;
    }
    const familyId = makeId("project-family");
    const primaryJob: Job = {
      id: makeId("job"),
      entryMethod: "new-project",
      buildLevel: "PCBA",
      familyId,
      assemblyRecipeId: "",
      assemblyRequirements: [],
      division,
      customer: fields.customer,
      jobNumber: fields.jobNumber,
      ksid: fields.ksid,
      pnName: fields.pnName,
      pn: fields.pn,
      rev: fields.rev,
      quantity: fields.quantity,
      projectType: fields.projectType as ProjectType,
      contact: fields.contact,
      dueDate: calculatedDueDate,
      customerDueDate: fields.customerDueDate,
      poNumber: fields.poNumber,
      quoteNumber: fields.quoteNumber,
      status: fields.status as JobStatus,
      specialProcesses: [
        polymerics ? "Polymerics" : "",
        externalTesting ? "External Testing" : "",
        faiReport ? "FAI Report" : "",
        otherProcess ? "Other" : "",
      ].filter(Boolean),
      otherSpecialProcess: otherProcess
        ? fields.otherSpecialProcess.trim()
        : "",
      otherSpecialProcessTurnDays: otherProcess
        ? Number(fields.otherSpecialProcessTurnDays)
        : 0,
      faiReportTurnDays: faiReport ? Math.max(0, Number(fields.faiReportTurnDays) || 0) : 0,
      polymericsOptions: selectedPoly,
      createdDate: fields.createdDate,
      fabricationDockDate: "",
      pcbDockDate: "",
      pcbArrived: false,
      fabricationTurnDays: Number(fields.fabricationTurnDays),
      assemblyTurnDays: Number(fields.assemblyTurnDays),
      polymericsTurnDays: polymerics ? Number(fields.polymericsTurnDays) : 0,
      externalTestingTurnDays: externalTesting
        ? Number(fields.externalTestingTurnDays)
        : 0,
      allPartsReceivedDate: "",
      noShortageList: false,
      acceptedPartials: false,
      partialDeliveries: [],
      smtDays: Number(fields.smtDays),
      workflowCompleted: ["project-creation"],
      shortages: [],
      notes: fields.initialNote
        ? [
            {
              id: makeId("note"),
              date: fields.createdDate,
              createdAt: new Date().toISOString(),
              text: fields.initialNote,
            },
          ]
        : [],
    };
    const linkedJobs = linkedDrafts.map((draft): Job => {
      const recipe = recipes.find((item) => item.id === draft.recipeId);
      const draftFields = draft.fields;
      const mechanicalDays = Number(draftFields.assemblyTurnDays) || 0;
      return {
        id: makeId("job"),
        entryMethod: "new-project",
        buildLevel: draft.level,
        familyId,
        assemblyRecipeId: recipe?.id ?? "",
        assemblyRequirements: recipe?.requirements.map((item) => ({
          ...item,
          id: makeId("job-requirement"),
        })) ?? [],
        division,
        customer: draftFields.customer,
        jobNumber: draftFields.jobNumber,
        ksid: draftFields.ksid,
        pnName: draftFields.pnName,
        pn: draftFields.pn,
        rev: draftFields.rev,
        quantity: draftFields.quantity,
        projectType: draftFields.projectType as ProjectType,
        contact: draftFields.contact,
        dueDate: addBusinessDays(draftFields.createdDate, mechanicalDays),
        customerDueDate: draftFields.customerDueDate,
        poNumber: draftFields.poNumber,
        quoteNumber: draftFields.quoteNumber,
        status:
          draft.level === "PCBA"
            ? (draftFields.status as JobStatus)
            : draft.level === "CCA"
              ? "Waiting for PCBAs"
              : "Waiting for CCAs",
        specialProcesses: [],
        otherSpecialProcess: "",
        otherSpecialProcessTurnDays: 0,
        polymericsOptions: [],
        createdDate: draftFields.createdDate,
        fabricationDockDate: "",
        pcbDockDate: "",
        pcbArrived: false,
        fabricationTurnDays: Number(draftFields.fabricationTurnDays) || 0,
        assemblyTurnDays: mechanicalDays,
        polymericsTurnDays: 0,
        externalTestingTurnDays: 0,
        allPartsReceivedDate: "",
        noShortageList: false,
        acceptedPartials: false,
        partialDeliveries: [],
        smtDays: Number(draftFields.smtDays) || 1,
        workflowCompleted: ["project-creation"],
        shortages: [],
        notes: draftFields.initialNote
          ? [
              {
                id: makeId("note"),
                date: draftFields.createdDate,
                createdAt: new Date().toISOString(),
                text: draftFields.initialNote,
              },
            ]
          : [],
      };
    });
    onCreate([primaryJob, ...linkedJobs]);
  }

  function addLinkedBuild(level: BuildLevel) {
    const draft = linkedBuildDraft(level, fields);
    if (level === "PCBA") {
      setAdditionalPcbas((current) => [...current, draft]);
    } else if (level === "CCA") {
      setCcaBuilds((current) => [...current, draft]);
    } else {
      setLruBuild(draft);
    }
  }

  function updateDraft(
    draft: LinkedBuildDraft,
    change: Partial<LinkedBuildDraft>,
    fieldChange?: Partial<JobDraft>,
  ) {
    const updated = {
      ...draft,
      ...change,
      fields: { ...draft.fields, ...(fieldChange ?? {}) },
    };
    if (draft.level === "PCBA") {
      setAdditionalPcbas((current) =>
        current.map((item) => (item.id === draft.id ? updated : item)),
      );
    } else if (draft.level === "CCA") {
      setCcaBuilds((current) =>
        current.map((item) => (item.id === draft.id ? updated : item)),
      );
    } else {
      setLruBuild(updated);
    }
  }

  function updateDraftKsid(draft: LinkedBuildDraft, value: string) {
    const profile = ksidProfileFor(value, ksidProfiles);
    updateDraft(
      draft,
      {},
      {
        ksid: value,
        ...(profile
          ? {
              customer: profile.customer,
              pnName: profile.pnName,
              pn: profile.pn,
              rev: profile.rev,
              contact: profile.contact,
            }
          : {}),
      },
    );
    if (profile) {
      setScanState(
        `KSID matched for ${draft.level}. Its PN details and recent customer folder were filled in and remain editable.`,
      );
    }
  }

  function selectDraftRecipe(draft: LinkedBuildDraft, recipeId: string) {
    const recipe = recipes.find((item) => item.id === recipeId);
    updateDraft(
      draft,
      { recipeId },
      recipe
        ? {
            pnName: draft.fields.pnName || recipe.name,
            pn: recipe.outputPn,
            rev: recipe.outputRev || draft.fields.rev,
          }
        : undefined,
    );
  }

  function copyFamilyDefaults(draft: LinkedBuildDraft) {
    updateDraft(draft, {}, {
      customer: fields.customer,
      contact: fields.contact,
      poNumber: fields.poNumber,
      quoteNumber: fields.quoteNumber,
      customerDueDate: fields.customerDueDate,
      createdDate: fields.createdDate,
    });
  }

  const fieldClass = (key: keyof JobDraft) =>
    missingFields.has(key) ? "missing-field" : "";
  const missingMark = (key: keyof JobDraft) =>
    missingFields.has(key) ? (
      <span className="missing-mark">★ Missing</span>
    ) : null;

  return (
    <div
      className="modal-layer"
      onMouseDown={(event) => event.target === event.currentTarget && onClose()}
    >
      <form
        className={`modal-card new-job-modal enhanced-job-form ${
          partKit ? "part-kit-mode" : mechanicalBuild ? "mechanical-mode" : ""
        } ${presetJobDrafts.length ? "preset-family-mode" : ""}`}
        onSubmit={submit}
        noValidate
      >
        <div className="modal-header">
          <div>
            <p className="section-kicker">Production booking</p>
            <h2>New project</h2>
            <p>
              Upload an Excel row or screenshot to prefill the form, then review
              the calculated schedule.
            </p>
          </div>
          <button
            type="button"
            className="icon-button"
            aria-label="Close"
            onClick={onClose}
          >
            <X />
          </button>
        </div>
        <div className="smart-import">
          <span className="smart-import-icon">
            <ImageIcon />
          </span>
          <div>
            <strong>Auto-fill project</strong>
            <small>
              Excel or screenshot: headers run across columns and each row is
              treated as one complete job.
            </small>
            {scanState && <em>{scanState}</em>}
          </div>
          <button
            type="button"
            className="button secondary"
            onClick={() => uploadRef.current?.click()}
          >
            <Upload size={16} /> Upload Excel or screenshot
          </button>
          <BufferedInput
            ref={uploadRef}
            type="file"
            hidden
            accept=".xlsx,.xls,.csv,image/*"
            onChange={importProject}
          />
        </div>
        <details className="excel-paste-disclosure">
          <summary>
            <span>
              <FileSpreadsheet size={16} />
              <strong>Paste table from Excel</strong>
            </span>
            <small>New Project Entry · click to expand or collapse</small>
            <ChevronDown size={16} aria-hidden="true" />
          </summary>
          <div className="excel-paste-import new-project-paste-import">
            <div>
              <small>
                Copy the header row and project row in Excel, then press CTRL+V
                here. The first data row fills this project entry.
              </small>
            </div>
            <BufferedTextarea
              aria-label="Paste Excel table for New Project"
              value={projectPaste}
              onChange={(event) => setProjectPaste(event.target.value)}
              onPaste={(event) => {
                const text = event.clipboardData.getData("text/plain");
                if (!text) return;
                event.preventDefault();
                importPastedProject(text);
              }}
              placeholder={'Customer Sub-Category / Folder\tJob #\tKSID\tPN Name\tPN#\tREV\tQTY'}
              rows={3}
            />
            <button
              type="button"
              className="button secondary small"
              onClick={() => importPastedProject()}
              disabled={!projectPaste.trim()}
            >
              <FileSpreadsheet size={15} /> Import pasted row
            </button>
          </div>
        </details>
        <section className="mechanical-preset-picker">
          <div>
            <strong>Preset Mechanical Config</strong>
            <small>
              Applies saved booking details and calculates every job QTY from the top assembly.
            </small>
          </div>
          <label className="mechanical-preset-dropdown">
            <span className="sr-only">Select Preset Mechanical Config</span>
            <select
              value={mechanicalRecipeId}
              onChange={(event) => {
                const recipe = recipes.find(
                  (item) => item.id === event.target.value,
                );
                if (recipe) applyMechanicalPreset(recipe);
                else {
                  setMechanicalRecipeId("");
                  setPresetJobDrafts([]);
                }
              }}
            >
              <option value="">Select a preset configuration…</option>
              {recipes.map((recipe) => (
                <option key={recipe.id} value={recipe.id}>
                  {recipe.outputLevel} · {recipe.name}
                </option>
              ))}
            </select>
            {!recipes.length && (
              <small>No presets saved. Add one under Settings → Preset Mechanical Configs.</small>
            )}
          </label>
        </section>
        {presetJobDrafts.length > 0 && (
          <section className="preset-family-review">
            <div className="preset-family-review-heading">
              <div>
                <p className="section-kicker">Preset project family</p>
                <h3>
                  Review {presetJobDrafts.length} separate job entr
                  {presetJobDrafts.length === 1 ? "y" : "ies"}
                </h3>
                <p>
                  Customer folder, business section, and contact stay shared
                  across the family. Every field remains editable.
                </p>
              </div>
              <label>
                Business Section
                <select
                  value={division}
                  onChange={(event) =>
                    setDivision(event.target.value as Division)
                  }
                >
                  <option>Commercial</option>
                  <option>Aerospace</option>
                </select>
              </label>
              <button
                type="button"
                className="button ghost small"
                onClick={() => {
                  setPresetJobDrafts([]);
                  setPresetReviewIndex(0);
                  setMechanicalRecipeId("");
                  setScanState("");
                }}
              >
                Clear preset
              </button>
            </div>
            {presetJobDrafts[presetReviewIndex] && (
              <LinkedBuildDraftCard
                draft={presetJobDrafts[presetReviewIndex]}
                index={presetReviewIndex}
                recipes={recipes}
                customerSuggestions={customerSuggestions}
                onUpdate={(change) =>
                  updatePresetDraft(
                    presetJobDrafts[presetReviewIndex].id,
                    change,
                  )
                }
                onRecipe={(recipeId) =>
                  setPresetJobDrafts((current) =>
                    current.map((draft) =>
                      draft.id === presetJobDrafts[presetReviewIndex].id
                        ? { ...draft, recipeId }
                        : draft,
                    ),
                  )
                }
                onKsid={(value) =>
                  updatePresetDraft(
                    presetJobDrafts[presetReviewIndex].id,
                    { ksid: value },
                  )
                }
                onKsidBlur={() =>
                  applyPresetDraftKsid(
                    presetJobDrafts[presetReviewIndex].id,
                    presetJobDrafts[presetReviewIndex].fields.ksid,
                  )
                }
                onCopyFamily={() => {
                  const top = presetJobDrafts[0]?.fields;
                  if (!top) return;
                  updatePresetDraft(presetJobDrafts[presetReviewIndex].id, {
                    customer: top.customer,
                    contact: top.contact,
                    customerDueDate: top.customerDueDate,
                    createdDate: top.createdDate,
                  });
                }}
                onRemove={() => {
                  const currentId = presetJobDrafts[presetReviewIndex].id;
                  setPresetJobDrafts((current) =>
                    current.filter((draft) => draft.id !== currentId),
                  );
                  setPresetReviewIndex((current) =>
                    Math.max(
                      0,
                      Math.min(current, presetJobDrafts.length - 2),
                    ),
                  );
                }}
              />
            )}
            <div className="legacy-review-actions preset-review-actions">
              <button
                type="button"
                className="button secondary"
                disabled={presetReviewIndex === 0}
                onClick={() =>
                  setPresetReviewIndex((current) => Math.max(0, current - 1))
                }
              >
                <ChevronLeft size={17} /> Previous job
              </button>
              <span>
                <strong>{presetReviewIndex + 1}</strong> /{" "}
                {presetJobDrafts.length}
              </span>
              <button
                type="button"
                className="button secondary"
                disabled={presetReviewIndex === presetJobDrafts.length - 1}
                onClick={() =>
                  setPresetReviewIndex((current) =>
                    Math.min(presetJobDrafts.length - 1, current + 1),
                  )
                }
              >
                Next job <ChevronRight size={17} />
              </button>
              <button className="button primary">
                <Plus size={16} /> Create {presetJobDrafts.length} Jobs
              </button>
            </div>
          </section>
        )}
        <fieldset
          className={`division-picker ${divisionMissing ? "missing-field" : ""}`}
        >
          <legend>
            Business section{" "}
            {divisionMissing && <span className="missing-mark">★ Missing</span>}
          </legend>
          {(["Commercial", "Aerospace"] as Division[]).map((item) => (
            <label key={item} className={division === item ? "selected" : ""}>
              <BufferedInput
                type="radio"
                checked={division === item && !divisionMissing}
                onChange={() => {
                  setDivision(item);
                  setDivisionMissing(false);
                }}
              />
              <span className={`division-icon ${item.toLowerCase()}`}>
                {item === "Commercial" ? <Factory /> : <Gauge />}
              </span>
              <span>
                <strong>{item}</strong>
                <small>Save in the {item} section</small>
              </span>
            </label>
          ))}
        </fieldset>
        <section className="mechanical-job-choice">
          <label className="mechanical-assembly-toggle">
            <BufferedInput
              type="checkbox"
              checked={mechanicalBuild}
              onChange={(event) => {
                setMechanicalBuild(event.target.checked);
                setLinkedJobIds([]);
                setMechanicalRecipeId("");
                setField("projectType", event.target.checked ? "Assembly Only" : "New");
                setField("status", event.target.checked ? "Waiting for PCBAs" : "Waiting on Parts");
              }}
            />
            <span>
              <strong>Mechanical Assembly Build</strong>
              <small>Create this entry as a separate CCA or LRU mechanical job.</small>
            </span>
          </label>
          {mechanicalBuild && (
            <div className="mechanical-level-setup">
              <fieldset className="assembly-level-picker">
                <legend>Mechanical build level</legend>
                {(["CCA", "LRU"] as const).map((level) => (
                  <label className={mechanicalLevel === level ? "selected" : ""} key={level}>
                    <BufferedInput
                      type="radio"
                      checked={mechanicalLevel === level}
                      onChange={() => {
                        setMechanicalLevel(level);
                        setMechanicalRecipeId("");
                        setLinkedJobIds([]);
                        setField("status", level === "CCA" ? "Waiting for PCBAs" : "Waiting for CCAs");
                      }}
                    />
                    <strong>{level} Level</strong>
                    <small>{level === "CCA" ? "Link completed PCBA jobs" : "Link completed CCA and PCBA jobs"}</small>
                  </label>
                ))}
              </fieldset>
              <div className="linked-job-selector">
                <strong>Select linked {mechanicalLevel === "CCA" ? "PCBA" : "CCA / PCBA"} jobs</strong>
                <small>Only jobs in the exact Customer Sub-Category / Folder are shown. Their PN# and REV become editable Assembly Config lines in this mechanical job.</small>
                {!fields.customer.trim() && <em>Enter the Customer Sub-Category / Folder first.</em>}
                {fields.customer.trim() && !eligibleLinkedJobs.length && <em>No eligible jobs are currently saved in this folder.</em>}
                {eligibleLinkedJobs.map((job) => (
                  <label key={job.id}>
                    <BufferedInput
                      type="checkbox"
                      checked={linkedJobIds.includes(job.id)}
                      onChange={(event) => setLinkedJobIds((current) => event.target.checked ? [...current, job.id] : current.filter((id) => id !== job.id))}
                    />
                    <span><strong>Job #{job.jobNumber}</strong><small>{job.pnName} · PN {job.pn} · Rev {job.rev} · QTY {job.quantity}</small></span>
                    <em>{job.completedQuantity ?? 0} completed</em>
                  </label>
                ))}
              </div>
            </div>
          )}
        </section>
        <div className="job-form-grid">
          <label className={`wide ${fieldClass("customer")}`}>
            Customer Sub-Category / Folder {missingMark("customer")}
            <BufferedInput
              list={`customer-folder-options-${division.toLowerCase()}`}
              value={fields.customer}
              onChange={(event) => setField("customer", event.target.value)}
              placeholder="Search an existing folder or type a new customer"
            />
            <datalist id={`customer-folder-options-${division.toLowerCase()}`}>
              {customerSuggestions.map((customer) => (
                <option key={customer} value={customer} />
              ))}
            </datalist>
          </label>
          <label className={fieldClass("jobNumber")}>
            {mechanicalBuild ? "MECH JOB #" : "Job #"} {missingMark("jobNumber")}
            <BufferedInput
              value={fields.jobNumber}
              onChange={(event) => setField("jobNumber", event.target.value)}
            />
          </label>
          <label className={fieldClass("ksid")}>
            KSID {missingMark("ksid")}
            <BufferedInput
              value={fields.ksid}
              onChange={(event) => setField("ksid", event.target.value)}
              onBlur={() => updatePrimaryKsid(fields.ksid)}
            />
          </label>
          <label className={`wide ${fieldClass("pnName")}`}>
            {mechanicalBuild ? `${mechanicalLevel} PN Name` : "PN Name"} {missingMark("pnName")}
            <BufferedInput
              value={fields.pnName}
              onChange={(event) => setField("pnName", event.target.value)}
            />
          </label>
          <label className={fieldClass("pn")}>
            {mechanicalBuild ? `${mechanicalLevel} PN` : "PN"} {missingMark("pn")}
            <BufferedInput
              value={fields.pn}
              onChange={(event) => setField("pn", event.target.value)}
              placeholder="Part number"
            />
          </label>
          <label className={fieldClass("rev")}>
            {mechanicalBuild ? `${mechanicalLevel} REV` : "Rev"} {missingMark("rev")}
            <BufferedInput
              value={fields.rev}
              onChange={(event) => setField("rev", event.target.value)}
            />
          </label>
          <label className={fieldClass("quantity")}>
            QTY {missingMark("quantity")}
            <BufferedInput
              inputMode="numeric"
              value={fields.quantity}
              onChange={(event) => setField("quantity", event.target.value)}
            />
          </label>
          <label className={fieldClass("projectType")}>
            Project Type {missingMark("projectType")}
            <select aria-label="Project Type"
              value={fields.projectType}
              onChange={(event) =>
                setField("projectType", event.target.value as ProjectType)
              }
            >
              <option value="">Select…</option>
              {projectTypes.map((item) => (
                <option key={item}>{item}</option>
              ))}
            </select>
          </label>
          <label className={fieldClass("contact")}>
            Contact {missingMark("contact")}
            <BufferedInput
              value={fields.contact}
              onChange={(event) => setField("contact", event.target.value)}
            />
          </label>
          <label>
            Customer Due Date <span>(optional)</span>
            <BufferedInput
              type="date"
              value={fields.customerDueDate}
              onChange={(event) =>
                setField("customerDueDate", event.target.value)
              }
            />
          </label>
          <label>
            PO# <span>(optional)</span>
            <BufferedInput
              value={fields.poNumber}
              onChange={(event) => setField("poNumber", event.target.value)}
            />
          </label>
          <label>
            Quote# <span>(optional)</span>
            <BufferedInput
              value={fields.quoteNumber}
              onChange={(event) => setField("quoteNumber", event.target.value)}
            />
          </label>
          <label className={fieldClass("status")}>
            Status {missingMark("status")}
            <select
              value={fields.status}
              disabled={partKit}
              onChange={(event) =>
                setField("status", event.target.value as JobStatus)
              }
            >
              <option value="">Select…</option>
              {jobStatuses.map((item) => (
                <option key={item}>{item}</option>
              ))}
            </select>
          </label>
          <label className={fieldClass("createdDate")}>
            Project Creation Date {missingMark("createdDate")}
            <BufferedInput
              type="date"
              value={fields.createdDate}
              onChange={(event) => setField("createdDate", event.target.value)}
            />
          </label>
        </div>
        {partKit && <p className="part-kit-info">Part Kit: no fabrication, PCB, or assembly turn time. The job completes when all shortage components are received.</p>}
        <section className="turn-time-section">
          <div>
            <p className="section-kicker">Business-day calculator</p>
            <h3>Due date turn times</h3>
            <p>
              Weekends, the listed U.S. holidays, and Christmas Eve are skipped.
            </p>
          </div>
          <div className="turn-time-grid">
            <label className={`pcba-turn ${fieldClass("fabricationTurnDays")}`}>
              Fabrication Turn Time {missingMark("fabricationTurnDays")}
              <BufferedInput
                type="number"
                min="0"
                value={fields.fabricationTurnDays}
                onChange={(event) =>
                  setField("fabricationTurnDays", event.target.value)
                }
              />
              <small>business days</small>
            </label>
            <label className={fieldClass("assemblyTurnDays")}>
              {mechanicalBuild ? "Mechanical Assembly Turn Time" : "Assembly Turn Time"} {missingMark("assemblyTurnDays")}
              <BufferedInput
                type="number"
                min="0"
                value={fields.assemblyTurnDays}
                onChange={(event) =>
                  setField("assemblyTurnDays", event.target.value)
                }
              />
              <small>business days</small>
            </label>
            <label className={`pcba-turn ${fieldClass("smtDays")}`}>
              SMT Turn Time {missingMark("smtDays")}
              <BufferedInput
                type="number"
                min="1"
                value={fields.smtDays}
                onChange={(event) => setField("smtDays", event.target.value)}
              />
              <small>within assembly</small>
            </label>
          </div>
        </section>
        <fieldset className="process-picker">
          <legend>Special Processes</legend>
          <label>
            <BufferedInput
              type="checkbox"
              checked={polymerics}
              onChange={(event) => {
                setPolymerics(event.target.checked);
                if (!event.target.checked)
                  setMissingFields((current) => {
                    const next = new Set(current);
                    next.delete("polymericsTurnDays");
                    return next;
                  });
              }}
            />{" "}
            Polymerics
          </label>
          <label>
            <BufferedInput
              type="checkbox"
              checked={externalTesting}
              onChange={(event) => {
                setExternalTesting(event.target.checked);
                if (!event.target.checked)
                  setMissingFields((current) => {
                    const next = new Set(current);
                    next.delete("externalTestingTurnDays");
                    return next;
                  });
              }}
            />{" "}
            External Testing
          </label>
          <label>
            <BufferedInput
              type="checkbox"
              checked={faiReport}
              onChange={(event) => setFaiReport(event.target.checked)}
            />{" "}
            FAI Report
          </label>
          <label>
            <BufferedInput
              type="checkbox"
              checked={otherProcess}
              onChange={(event) => {
                setOtherProcess(event.target.checked);
                if (!event.target.checked)
                  setMissingFields((current) => {
                    const next = new Set(current);
                    next.delete("otherSpecialProcess");
                    next.delete("otherSpecialProcessTurnDays");
                    return next;
                  });
              }}
            />{" "}
            Other
          </label>
          {polymerics && (
            <div className="special-process-detail">
              <div className="polymerics-options">
                <span>Polymerics options</span>
                {polymericsOptions.map((item) => (
                  <label key={item}>
                    <BufferedInput
                      type="checkbox"
                      checked={selectedPoly.includes(item)}
                      onChange={(event) =>
                        setSelectedPoly((current) =>
                          event.target.checked
                            ? [...current, item]
                            : current.filter((value) => value !== item),
                        )
                      }
                    />{" "}
                    {item}
                  </label>
                ))}
              </div>
              <label className={fieldClass("polymericsTurnDays")}>
                Polymerics Turn Time {missingMark("polymericsTurnDays")}
                <BufferedInput
                  type="number"
                  min="0"
                  value={fields.polymericsTurnDays}
                  onChange={(event) =>
                    setField("polymericsTurnDays", event.target.value)
                  }
                />{" "}
                business days
              </label>
            </div>
          )}
          {faiReport && (
            <div className="special-process-detail"><label>FAI Report Turn Time
              <BufferedInput type="number" min="0" value={fields.faiReportTurnDays ?? ""} onChange={event => setField("faiReportTurnDays", event.target.value)} /> business days
            </label></div>
          )}
          {externalTesting && (
            <div className="special-process-detail">
              <strong>External Testing</strong>
              <label className={fieldClass("externalTestingTurnDays")}>
                External Testing Turn Time{" "}
                {missingMark("externalTestingTurnDays")}
                <BufferedInput
                  type="number"
                  min="0"
                  value={fields.externalTestingTurnDays}
                  onChange={(event) =>
                    setField("externalTestingTurnDays", event.target.value)
                  }
                />{" "}
                business days
              </label>
            </div>
          )}
          {otherProcess && (
            <div className="special-process-detail">
              <label className={fieldClass("otherSpecialProcess")}>
                Describe the other special process
                {missingMark("otherSpecialProcess")}
                <BufferedInput
                  value={fields.otherSpecialProcess}
                  onChange={(event) =>
                    setField("otherSpecialProcess", event.target.value)
                  }
                  placeholder="Type the required process"
                />
              </label>
              <label className={fieldClass("otherSpecialProcessTurnDays")}>
                Other Turn Time {missingMark("otherSpecialProcessTurnDays")}
                <BufferedInput
                  type="number"
                  min="0"
                  value={fields.otherSpecialProcessTurnDays}
                  onChange={(event) =>
                    setField("otherSpecialProcessTurnDays", event.target.value)
                  }
                />{" "}
                business days
              </label>
            </div>
          )}
        </fieldset>
        <div className="calculated-schedule">
          <div>
            <small>Total Turn Time</small>
            <strong>{totalTurnDays} business days</strong>
            <em>Fab + assembly + special processes</em>
          </div>
          <div className="calculated-due">
            <small>Calculated Due Date</small>
            <strong>{dateLabel(calculatedDueDate)}</strong>
            <em>
              {fields.customerDueDate
                ? `Customer due: ${dateLabel(fields.customerDueDate)}`
                : "No customer due date entered"}
            </em>
          </div>
        </div>
        <section className="linked-build-booking">
          <div className="linked-build-heading">
            <div>
              <p className="section-kicker">Optional Project Family</p>
              <h3>PCBA → CCA → LRU</h3>
              <p>
                Add only the linked builds needed for this project. Every entry becomes
                its own job and receives a separate shortage list.
              </p>
            </div>
            <button
              type="button"
              className="button secondary small"
              onClick={() => addLinkedBuild("PCBA")}
            >
              <Plus size={15} /> Add another PCBA
            </button>
          </div>
          {additionalPcbas.map((draft, index) => (
            <LinkedBuildDraftCard
              key={draft.id}
              draft={draft}
              index={index}
              recipes={recipes}
              onUpdate={(fieldChange) => updateDraft(draft, {}, fieldChange)}
              onRecipe={(recipeId) => selectDraftRecipe(draft, recipeId)}
              onKsid={(value) => updateDraft(draft, {}, { ksid: value })}
              onKsidBlur={() => updateDraftKsid(draft, draft.fields.ksid)}
              onCopyFamily={() => copyFamilyDefaults(draft)}
              onRemove={() =>
                setAdditionalPcbas((current) =>
                  current.filter((item) => item.id !== draft.id),
                )
              }
            />
          ))}
          <label className="mechanical-assembly-toggle">
            <BufferedInput
              type="checkbox"
              checked={includeMechanicalAssembly}
              onChange={(event) => {
                const checked = event.target.checked;
                setIncludeMechanicalAssembly(checked);
                if (checked && !ccaBuilds.length) addLinkedBuild("CCA");
                if (!checked) {
                  setIncludeLru(false);
                  setLruBuild(null);
                }
              }}
            />
            <span>
              <strong>Add Mechanical Assembly</strong>
              <small>Add one or more optional CCA builds after PCBA production.</small>
            </span>
          </label>
          {includeMechanicalAssembly && (
            <div className="assembly-booking-stage">
              <div className="assembly-stage-title">
                <div>
                  <span className="build-level-badge cca">CCA</span>
                  <strong>CCA Mechanical Assembly</strong>
                  <small>Each CCA uses its selected PCBA configuration.</small>
                </div>
                <button type="button" className="button secondary small" onClick={() => addLinkedBuild("CCA")}>
                  <Plus size={15} /> Add another CCA
                </button>
              </div>
              {ccaBuilds.map((draft, index) => (
                <LinkedBuildDraftCard
                  key={draft.id}
                  draft={draft}
                  index={index}
                  recipes={recipes}
                  onUpdate={(fieldChange) => updateDraft(draft, {}, fieldChange)}
                  onRecipe={(recipeId) => selectDraftRecipe(draft, recipeId)}
                  onKsid={(value) => updateDraft(draft, {}, { ksid: value })}
                  onKsidBlur={() => updateDraftKsid(draft, draft.fields.ksid)}
                  onCopyFamily={() => copyFamilyDefaults(draft)}
                  onRemove={() =>
                    setCcaBuilds((current) =>
                      current.filter((item) => item.id !== draft.id),
                    )
                  }
                />
              ))}
              <label className="mechanical-assembly-toggle lru-toggle">
                <BufferedInput
                  type="checkbox"
                  checked={includeLru}
                  onChange={(event) => {
                    const checked = event.target.checked;
                    setIncludeLru(checked);
                    if (checked && !lruBuild) addLinkedBuild("LRU");
                    if (!checked) setLruBuild(null);
                  }}
                />
                <span>
                  <strong>Build these CCAs into an LRU</strong>
                  <small>Optional final chassis assembly using the selected LRU configuration.</small>
                </span>
              </label>
              {includeLru && lruBuild && (
                <LinkedBuildDraftCard
                  draft={lruBuild}
                  index={0}
                  recipes={recipes}
                  onUpdate={(fieldChange) => updateDraft(lruBuild, {}, fieldChange)}
                  onRecipe={(recipeId) => selectDraftRecipe(lruBuild, recipeId)}
                  onKsid={(value) => updateDraft(lruBuild, {}, { ksid: value })}
                  onKsidBlur={() => updateDraftKsid(lruBuild, lruBuild.fields.ksid)}
                  onCopyFamily={() => copyFamilyDefaults(lruBuild)}
                  onRemove={() => {
                    setIncludeLru(false);
                    setLruBuild(null);
                  }}
                />
              )}
            </div>
          )}
        </section>
        <label className="initial-note">
          Initial dated note <span>(optional)</span>
          <BufferedTextarea
            rows={3}
            value={fields.initialNote}
            onChange={(event) => setField("initialNote", event.target.value)}
          />
        </label>
        <div className="modal-actions">
          <button type="button" className="button ghost" onClick={onClose}>
            Cancel
          </button>
          <button className="button primary">
            <Plus size={16} /> {partKit ? "Create Part Kit" : "Create Project Family"}
          </button>
        </div>
      </form>
    </div>
  );
}

function LinkedBuildDraftCard({
  draft,
  index,
  recipes,
  customerSuggestions = [],
  onUpdate,
  onRecipe,
  onKsid,
  onKsidBlur,
  onCopyFamily,
  onRemove,
}: {
  draft: LinkedBuildDraft;
  index: number;
  recipes: AssemblyRecipe[];
  customerSuggestions?: string[];
  onUpdate: (change: Partial<JobDraft>) => void;
  onRecipe: (recipeId: string) => void;
  onKsid: (value: string) => void;
  onKsidBlur: () => void;
  onCopyFamily: () => void;
  onRemove: () => void;
}) {
  const customerListId = `preset-customer-folders-${draft.id}`;
  const matchingRecipes = recipes.filter(
    (recipe) => recipe.outputLevel === draft.level,
  );
  const selectedRecipe = matchingRecipes.find(
    (recipe) => recipe.id === draft.recipeId,
  );
  const required = (key: keyof JobDraft) =>
    !String(draft.fields[key]).trim() ? "missing-field" : "";
  const set = <Key extends keyof JobDraft>(key: Key, value: JobDraft[Key]) =>
    onUpdate({ [key]: value } as Partial<JobDraft>);

  return (
    <article className={`linked-build-card ${draft.level.toLowerCase()}`}>
      <header>
        <div>
          <span className={`build-level-badge ${draft.level.toLowerCase()}`}>
            {draft.level}
          </span>
          <strong>
            {draft.level} Build {index + 1}
          </strong>
          <small>
            {draft.level === "PCBA"
              ? "Additional PCBA in this Project Family"
              : "Optional mechanical assembly job"}
          </small>
        </div>
        <div className="linked-build-actions">
          <button type="button" className="button ghost small" onClick={onCopyFamily}>
            <Copy size={14} /> Copy family defaults
          </button>
          <button type="button" className="icon-button" aria-label={`Remove ${draft.level} build`} onClick={onRemove}>
            <Trash2 size={16} />
          </button>
        </div>
      </header>
      {draft.level !== "PCBA" && (
        <div className="linked-config-select">
          <label className={!draft.recipeId ? "missing-field" : ""}>
            {draft.level} Configuration
            <select value={draft.recipeId} onChange={(event) => onRecipe(event.target.value)}>
              <option value="">Select saved configuration…</option>
              {matchingRecipes.map((recipe) => (
                <option key={recipe.id} value={recipe.id}>
                  {recipe.name} · {recipe.outputPn}
                </option>
              ))}
            </select>
          </label>
          {selectedRecipe ? (
            <div className="linked-recipe-preview">
              {selectedRecipe.requirements.map((item) => (
                <span key={item.id}>
                  {item.quantityPerAssembly}× {item.inputLevel} {item.pn}
                  {item.rev ? ` Rev ${item.rev}` : ""}
                </span>
              ))}
            </div>
          ) : (
            <small>
              Save {draft.level} recipes in Assembly Configuration before booking.
            </small>
          )}
        </div>
      )}
      <div className="job-form-grid linked-job-grid">
        <label className={`wide ${required("customer")}`}>
          Customer Sub-Category / Folder
          <BufferedInput
            list={customerListId}
            value={draft.fields.customer}
            onChange={(event) => set("customer", event.target.value)}
            placeholder="Choose an existing folder or type a new one"
          />
          <datalist id={customerListId}>
            {customerSuggestions.map((customer) => (
              <option key={customer} value={customer} />
            ))}
          </datalist>
        </label>
        <label className={required("jobNumber")}>
          Job #
          <BufferedInput value={draft.fields.jobNumber} onChange={(event) => set("jobNumber", event.target.value)} />
        </label>
        <label className={required("ksid")}>
          KSID
          <BufferedInput
            value={draft.fields.ksid}
            onChange={(event) => onKsid(event.target.value)}
            onBlur={onKsidBlur}
          />
        </label>
        <label className={`wide ${required("pnName")}`}>
          PN Name
          <BufferedInput value={draft.fields.pnName} onChange={(event) => set("pnName", event.target.value)} />
        </label>
        <label className={required("pn")}>
          PN#
          <BufferedInput value={draft.fields.pn} onChange={(event) => set("pn", event.target.value)} />
        </label>
        <label className={required("rev")}>
          Rev
          <BufferedInput value={draft.fields.rev} onChange={(event) => set("rev", event.target.value)} />
        </label>
        <label className={required("quantity")}>
          QTY
          <BufferedInput inputMode="numeric" value={draft.fields.quantity} onChange={(event) => set("quantity", event.target.value)} />
        </label>
        <label>
          Project Type
          <select value={draft.fields.projectType} onChange={(event) => set("projectType", event.target.value as ProjectType)}>
            {projectTypes.filter(item => item !== "Part Kit").map((item) => <option key={item}>{item}</option>)}
          </select>
        </label>
        <label className={required("contact")}>
          Contact
          <BufferedInput value={draft.fields.contact} onChange={(event) => set("contact", event.target.value)} />
        </label>
        <label>
          Customer Due Date <span>(optional)</span>
          <BufferedInput type="date" value={draft.fields.customerDueDate} onChange={(event) => set("customerDueDate", event.target.value)} />
        </label>
        <label>
          PO# <span>(inherited, editable)</span>
          <BufferedInput value={draft.fields.poNumber} onChange={(event) => set("poNumber", event.target.value)} />
        </label>
        <label>
          Quote# <span>(inherited, editable)</span>
          <BufferedInput value={draft.fields.quoteNumber} onChange={(event) => set("quoteNumber", event.target.value)} />
        </label>
        <label className={required("createdDate")}>
          Project Creation Date
          <BufferedInput type="date" value={draft.fields.createdDate} onChange={(event) => set("createdDate", event.target.value)} />
        </label>
        <label className={required("assemblyTurnDays")}>
          {draft.level === "PCBA" ? "Assembly Turn Time" : "Mechanical Assembly Turn Time"}
          <BufferedInput type="number" min="0" value={draft.fields.assemblyTurnDays} onChange={(event) => set("assemblyTurnDays", event.target.value)} />
        </label>
        {draft.level === "PCBA" && (
          <>
            <label>
              Fabrication Turn Time
              <BufferedInput type="number" min="0" value={draft.fields.fabricationTurnDays} onChange={(event) => set("fabricationTurnDays", event.target.value)} />
            </label>
            <label>
              SMT Turn Time
              <BufferedInput type="number" min="1" value={draft.fields.smtDays} onChange={(event) => set("smtDays", event.target.value)} />
            </label>
          </>
        )}
        <label className="wide">
          Initial Note <span>(optional)</span>
          <BufferedInput value={draft.fields.initialNote} onChange={(event) => set("initialNote", event.target.value)} />
        </label>
      </div>
    </article>
  );
}

function JobDrawer({
  job,
  jobs,
  recipes,
  onClose,
  onOpen,
  onUpdate,
  onDelete,
  notify,
}: {
  job: Job;
  jobs: Job[];
  recipes: AssemblyRecipe[];
  onClose: () => void;
  onOpen: (id: string) => void;
  onUpdate: (change: Partial<Job>) => void;
  onDelete: () => void;
  notify: (message: string) => void;
}) {
  const [noteDate, setNoteDate] = useState(chicagoDateKey());
  const [noteText, setNoteText] = useState("");
  const [editingNoteId, setEditingNoteId] = useState<string | null>(null);
  const [editingNoteText, setEditingNoteText] = useState("");
  const [editingDetails, setEditingDetails] = useState(false);
  const [partialQty, setPartialQty] = useState("");
  const [partialDueDate, setPartialDueDate] = useState("");
  const [partialComments, setPartialComments] = useState("");
  const [releaseDate, setReleaseDate] = useState(chicagoDateKey());
  const [releaseQuantity, setReleaseQuantity] = useState("");
  const [completedQuantityDraft, setCompletedQuantityDraft] = useState(String(job.completedQuantity ?? 0));
  const [shortageScanState, setShortageScanState] = useState("");
  const shortageUploadRef = useRef<HTMLInputElement>(null);
  const shortageDue = addBusinessDays(job.createdDate, 2);
  const buildLevel = jobBuildLevel(job);
  const partKit = isPartKit(job);
  const familyJobs = [
    job,
    ...linkedJobsFor(job, jobs),
  ].filter(
    (candidate, index, all) =>
      all.findIndex((item) => item.id === candidate.id) === index,
  ).sort((a, b) => {
    const levelOrder: Record<BuildLevel, number> = { PCBA: 0, CCA: 1, LRU: 2 };
    return (
      levelOrder[jobBuildLevel(a)] - levelOrder[jobBuildLevel(b)] ||
      a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }) ||
      a.id.localeCompare(b.id)
    );
  });
  const linkedMechanicalJobs = jobs.filter(
    (candidate) =>
      jobBuildLevel(candidate) !== "PCBA" &&
      linkedJobsFor(candidate, jobs).some((input) => input.id === job.id),
  );
  const linkedFamilyIds = new Set(
    linkedJobsFor(job, jobs).map((candidate) => candidate.id),
  );
  const additionalAssemblyInputJobs =
    buildLevel === "PCBA"
      ? []
      : jobs
          .filter((candidate) => {
            const candidateLevel = jobBuildLevel(candidate);
            const validInputLevel =
              buildLevel === "CCA"
                ? candidateLevel === "PCBA"
                : candidateLevel === "CCA" || candidateLevel === "PCBA";
            return (
              candidate.id !== job.id &&
              !isPartKit(candidate) &&
              validInputLevel &&
              !linkedFamilyIds.has(candidate.id) &&
              candidate.division === job.division &&
              candidate.customer.trim().toLowerCase() ===
                job.customer.trim().toLowerCase()
            );
          })
          .sort((a, b) =>
            a.jobNumber.localeCompare(b.jobNumber, undefined, { numeric: true }),
          );
  const requirementProgress = assemblyRequirementProgress(job, jobs);
  const assemblyRecipe = recipes.find((recipe) => recipe.id === job.assemblyRecipeId);
  const buildableQuantity = buildableAssemblyQuantity(job, jobs);
  const scheduledQuantity = (job.mechanicalShipments ?? []).reduce((sum, batch) => sum + Number(batch.quantity || 0), 0);
  const completedShipmentQuantity = (job.mechanicalShipments ?? []).filter((batch) => batch.completed).reduce((sum, batch) => sum + Number(batch.quantity || 0), 0);
  const remainingQuantity = Math.max(0, quantityNumber(job.quantity) - (job.completedQuantity ?? 0));
  useEffect(() => {
    setCompletedQuantityDraft(String(job.completedQuantity ?? 0));
  }, [job.id, job.completedQuantity]);
  const shipmentDates = mechanicalShipmentDates(job, jobs);
  const hasMechanicalShipments = Boolean(job.mechanicalShipments?.length);
  const activeMechanicalShipment = (job.mechanicalShipments ?? [])
    .map((batch, index) => ({ batch, index, date: shipmentDates[index] || "" }))
    .filter(({ batch }) => !batch.completed)
    .sort((a, b) => (a.date || "9999-12-31").localeCompare(b.date || "9999-12-31") || a.index - b.index)[0];
  const allMechanicalShipmentsCompleted = hasMechanicalShipments && !activeMechanicalShipment;
  const completedScheduleDate = allMechanicalShipmentsCompleted && remainingQuantity === 0 ? latestDate(shipmentDates) : "";
  const mechanicalWorkflowCompleted = activeMechanicalShipment?.batch.workflowCompleted ?? [];
  const activeShipmentLabel = activeMechanicalShipment ? `Shipment ${activeMechanicalShipment.index + 1}` : "";
  const readyDate = materialsReadyDate(job);
  const kittingDue = addBusinessDays(readyDate, 1);
  const smtDue = addBusinessDays(kittingDue, job.smtDays);
  const assemblyDue = addBusinessDays(readyDate, job.assemblyTurnDays);
  const mechanicalAssemblyDue = hasMechanicalShipments
    ? (activeMechanicalShipment?.date || completedScheduleDate)
    : job.mechanicalAssemblyStartDate
      ? addBusinessDays(job.mechanicalAssemblyStartDate, job.assemblyTurnDays)
      : "";
  let processCursor = buildLevel === "PCBA" ? assemblyDue : mechanicalAssemblyDue;
  const specialProcessSchedule = orderedSpecialProcesses(job).map((process) => {
    processCursor = processCursor
      ? addBusinessDays(processCursor, specialProcessDays(job, process))
      : "";
    return {
      process,
      key: specialProcessMilestoneKey(process),
      name: specialProcessLabel(job, process),
      days: specialProcessDays(job, process),
      date: processCursor,
    };
  });
  const computedKryptonDockDate = jobKryptonDockDate(job, jobs);
  type Milestone = {
    key: string;
    name: string;
    date: string;
    rule: string;
    done: boolean;
    checkOnly?: boolean;
    locked?: boolean;
  };
  const pcbaMilestones: Milestone[] = [
    {
      key: "project-creation",
      name: "Project Creation",
      date: job.createdDate,
      rule: "Booked date",
      done: true,
    },
    {
      key: "shortage-list",
      name: "Shortage List",
      date:
        job.noShortageList ||
        (job.shortages.length > 0 &&
          job.shortages.every((item) => item.complete))
          ? job.allPartsReceivedDate
          : shortageDue,
      rule:
        job.noShortageList ||
        (job.shortages.length > 0 &&
          job.shortages.every((item) => item.complete))
          ? `Completed${job.allPartsReceivedDate ? ` ${dateLabel(job.allPartsReceivedDate)}` : ""}`
          : "2 business days from project creation",
      done:
        job.workflowCompleted.includes("shortage-list") ||
        job.noShortageList ||
        (job.shortages.length > 0 &&
          job.shortages.every((item) => item.complete)),
    },
    {
      key: "fabrication-dock",
      name: "Fabrication",
      date: "",
      rule: "Check when fabrication is complete",
      done: job.workflowCompleted.includes("fabrication-dock"),
      checkOnly: true,
    },
    {
      key: "pcb-arrived",
      name: "PCB Dock Date",
      date: job.pcbDockDate,
      rule: job.pcbDockDate
        ? "Confirm the PCB arrived"
        : "Enter the PCB Dock Date below",
      done: job.workflowCompleted.includes("pcb-arrived") || job.pcbArrived,
    },
    {
      key: "kitting",
      name: "Kitting Assembly",
      date: kittingDue,
      rule: "1 business day after PCBs and all components are available",
      done: job.workflowCompleted.includes("kitting"),
    },
    {
      key: "smt",
      name: "SMT Process",
      date: smtDue,
      rule: `${job.smtDays} day${job.smtDays === 1 ? "" : "s"} selected`,
      done:
        job.workflowCompleted.includes("smt") ||
        [
          "Visual QC",
          "Testing",
          "Rework",
          "Shipping QC",
          "Complete",
        ].includes(job.status),
    },
    ...specialProcessSchedule.map((item, index) => ({
      key: item.key,
      name: item.name,
      date: item.date,
      rule: item.days
        ? `${item.days} business day${item.days === 1 ? "" : "s"}`
        : "Required special process",
      done:
        job.workflowCompleted.includes(item.key) ||
        job.status === "Complete" ||
        specialProcessSchedule.findIndex(
          (candidate) => candidate.name === job.status,
        ) > index,
    })),
    {
      key: "krypton-dock",
      name: "Krypton Dock Date",
      date: computedKryptonDockDate,
      rule:
        `${kryptonDockDriver(job)} · then adds assembly and special-process turn times`,
      done:
        job.workflowCompleted.includes("krypton-dock") ||
        job.status === "Complete",
    },
  ];
  const assemblyInputsReady = buildableQuantity > 0;
  const mechanicalTimelineStarted = Boolean(job.mechanicalAssemblyStartDate);
  const awaitingPcbaRule = "Not Set - Awaiting PCBAs";
  const milestones: Milestone[] = partKit ? [
    {...pcbaMilestones[0], locked:true},
    {key:"shortage-list", name:"Shortage List", date:job.allPartsReceivedDate || shortageDue, rule:"Completes automatically when all shortage items are received", done:job.status === "Complete", locked:true},
  ] : buildLevel === "PCBA"
      ? pcbaMilestones
      : [
          {
            key: "assembly-inputs",
            name: buildLevel === "CCA" ? "PCBA Completion" : "CCA Completion",
            date: mechanicalTimelineStarted ? latestLinkedReleaseDate(job, jobs) : "",
            rule: mechanicalTimelineStarted && assemblyInputsReady
              ? `${buildableQuantity} ${buildLevel}${buildableQuantity === 1 ? "" : "s"} currently buildable`
              : awaitingPcbaRule,
            done: assemblyInputsReady,
            checkOnly: true,
            locked: true,
          },
          {
            key: "shortage-list",
            name: "Shortage List Completion",
            date: !mechanicalTimelineStarted
              ? ""
              : job.noShortageList ||
                  (job.shortages.length > 0 && job.shortages.every((item) => item.complete))
                ? job.allPartsReceivedDate
                : shortageDue,
            rule: !mechanicalTimelineStarted
              ? awaitingPcbaRule
              : job.noShortageList ||
              (job.shortages.length > 0 && job.shortages.every((item) => item.complete))
                ? `Completed${job.allPartsReceivedDate ? ` ${dateLabel(job.allPartsReceivedDate)}` : ""}`
                : "Complete or waive the mechanical job shortage list",
            done:
              job.workflowCompleted.includes("shortage-list") ||
              job.noShortageList ||
              (job.shortages.length > 0 && job.shortages.every((item) => item.complete)),
          },
          {
            key: "mechanical-assembly",
            name:
              buildLevel === "CCA"
                ? "CCA Mechanical Assembly"
                : "LRU Mechanical Assembly",
            date: mechanicalAssemblyDue,
            rule: hasMechanicalShipments
              ? activeMechanicalShipment
                ? `${activeShipmentLabel}: ${activeMechanicalShipment.batch.mechanicalTurnDays} business day${activeMechanicalShipment.batch.mechanicalTurnDays === 1 ? "" : "s"} (MECH Turn Time)`
                : "All scheduled shipments completed"
              : mechanicalTimelineStarted
                ? `${job.assemblyTurnDays} business day${job.assemblyTurnDays === 1 ? "" : "s"} (no split shipments scheduled)`
                : awaitingPcbaRule,
            done: hasMechanicalShipments
              ? allMechanicalShipmentsCompleted || mechanicalWorkflowCompleted.includes("mechanical-assembly")
              : job.workflowCompleted.includes("mechanical-assembly") || job.status === "Complete",
            locked: hasMechanicalShipments
              ? !activeMechanicalShipment || (!mechanicalWorkflowCompleted.includes("mechanical-assembly") && (!assemblyInputsReady || !assemblyShortagesReady(job)))
              : !job.workflowCompleted.includes("mechanical-assembly") && (!assemblyInputsReady || !assemblyShortagesReady(job)),
          },
          ...specialProcessSchedule.map((item, index) => ({
            key: item.key,
            name: item.name,
            date: hasMechanicalShipments ? (activeMechanicalShipment ? item.date : "") : mechanicalTimelineStarted ? item.date : "",
            rule: hasMechanicalShipments && activeMechanicalShipment
              ? `${activeShipmentLabel}: ${item.days ? `${item.days} business day${item.days === 1 ? "" : "s"}` : "Required special process"}`
              : hasMechanicalShipments ? "All scheduled shipments completed"
              : mechanicalTimelineStarted
                ? item.days ? `${item.days} business day${item.days === 1 ? "" : "s"}` : "Required special process"
                : awaitingPcbaRule,
            done: hasMechanicalShipments
              ? allMechanicalShipmentsCompleted || mechanicalWorkflowCompleted.includes(item.key)
              : job.workflowCompleted.includes(item.key) || job.status === "Complete" ||
                specialProcessSchedule.findIndex((candidate) => candidate.name === job.status) > index,
            locked: hasMechanicalShipments && !activeMechanicalShipment,
          })),
          {
            key: "krypton-dock",
            name: `${buildLevel} Dock Date`,
            date: hasMechanicalShipments ? activeMechanicalShipment?.date || completedScheduleDate : computedKryptonDockDate,
            rule: hasMechanicalShipments
              ? activeMechanicalShipment
                ? `${activeShipmentLabel}: Calculated Dock Date`
                : remainingQuantity > 0 ? "All scheduled shipments completed. Add a shipment for the remaining quantity." : "All scheduled shipments completed"
              : mechanicalTimelineStarted
                ? "Final tracking and closeout for this assembly job"
                : awaitingPcbaRule,
            done: hasMechanicalShipments ? allMechanicalShipmentsCompleted && remainingQuantity === 0
              : job.workflowCompleted.includes("krypton-dock") || job.status === "Complete",
            locked: hasMechanicalShipments && !activeMechanicalShipment,
          },
        ];
  function toggleMilestone(key: string) {
    if (key === "assembly-inputs") return;
    if (buildLevel !== "PCBA" && hasMechanicalShipments && key !== "shortage-list") {
      if (!activeMechanicalShipment) return;
      const { batch } = activeMechanicalShipment;
      if (key === "krypton-dock") {
        updateMechanicalShipment(batch.id, { completed: true, workflowCompleted: [...new Set([...mechanicalWorkflowCompleted, "mechanical-assembly", "krypton-dock"])] });
        return;
      }
      const completed = mechanicalWorkflowCompleted.includes(key);
      updateMechanicalShipment(batch.id, { workflowCompleted: completed
        ? mechanicalWorkflowCompleted.filter(item => item !== key)
        : [...mechanicalWorkflowCompleted, key] },
        key === "mechanical-assembly" ? (completed ? "Mechanical Assembly" : "Testing") : undefined);
      return;
    }
    const completed = job.workflowCompleted.includes(key);
    onUpdate({
      workflowCompleted: completed
        ? job.workflowCompleted.filter((item) => item !== key)
        : [...job.workflowCompleted, key],
      ...(key === "kitting" && completed
        ? { allPartsReceivedDate: "" }
        : {}),
      ...(key === "kitting" && !completed && ["Waiting on Parts", "Kitting", "On Hold"].includes(job.status) ? { status: "SMT" as JobStatus } : {}),
      ...(key === "smt" && !completed ? { status: "TH ASSY" as JobStatus } : {}),
      ...(key === "krypton-dock"
        ? { status: completed ? (buildLevel === "PCBA" ? "Shipping QC" : "Testing") : "Complete" }
        : {}),
      ...(key === "mechanical-assembly"
        ? {
            status: completed
              ? (assemblyInputsReady && assemblyShortagesReady(job)
                  ? "Ready for Mechanical Assembly"
                  : buildLevel === "CCA"
                    ? "Waiting for PCBAs"
                    : "Waiting for CCAs")
              : "Testing",
            mechanicalStatusManuallySet: false,
          }
        : {}),
    });
  }
  function updateTrackingInformation(value: string) {
    if (buildLevel !== "PCBA" && hasMechanicalShipments) {
      if (activeMechanicalShipment) updateMechanicalShipment(activeMechanicalShipment.batch.id, { trackingInformation: value });
      return;
    }
    const trackingInformation = value;
    const hasTracking = value.trim().length > 0;
    onUpdate({
      trackingInformation,
      ...(hasTracking
        ? {
            status: "Complete",
            workflowCompleted: Array.from(
              new Set([...job.workflowCompleted, "krypton-dock"]),
            ),
          }
        : {}),
    });
    if (hasTracking && job.status !== "Complete") {
      notify("Tracking saved. Krypton Dock Date checked and job moved to Completed.");
    }
  }
  function submitQuantityRelease(event: FormEvent) {
    event.preventDefault();
    const releasedQuantity = Math.max(0, Math.floor(Number(releaseQuantity) || 0));
    const currentCompleted = job.completedQuantity ?? 0;
    const remaining = Math.max(0, quantityNumber(job.quantity) - currentCompleted);
    if (!releasedQuantity) {
      notify("Enter the completed QTY to release.");
      return;
    }
    if (!releaseDate) {
      notify("Select a release date.");
      return;
    }
    if (releasedQuantity > remaining) {
      notify(`Only QTY ${remaining} remains available to release.`);
      return;
    }
    const completedQuantity = currentCompleted + releasedQuantity;
    const quantityReleases = [
      ...(job.quantityReleases ?? []),
      {
        id: makeId("quantity-release"),
        quantity: releasedQuantity,
        date: releaseDate,
      },
    ];
    onUpdate({
      completedQuantity,
      quantityReleases,
      status:
        completedQuantity >= quantityNumber(job.quantity)
          ? "Complete"
          : job.status === "Complete"
            ? "Shipping QC"
            : job.status,
    });
    setReleaseQuantity("");
    notify(`QTY ${releasedQuantity} was released on ${dateLabel(releaseDate)}.`);
  }
  function saveCompletedQuantity() {
    if (completedQuantityDraft === "") {
      notify("Completed QTY is missing.");
      return;
    }
    const totalQuantity = quantityNumber(job.quantity);
    const completedQuantity = Math.min(totalQuantity, Math.max(0, Math.floor(Number(completedQuantityDraft) || 0)));
    const existingReleases = [...(job.quantityReleases ?? [])];
    let quantityReleases: QuantityRelease[] = [];
    if (completedQuantity > 0) {
      let remaining = completedQuantity;
      quantityReleases = existingReleases.flatMap((release) => {
        if (remaining <= 0) return [];
        const quantity = Math.min(release.quantity, remaining);
        remaining -= quantity;
        return quantity > 0 ? [{ ...release, quantity }] : [];
      });
      if (remaining > 0) {
        if (quantityReleases.length) {
          const lastIndex = quantityReleases.length - 1;
          quantityReleases[lastIndex] = {
            ...quantityReleases[lastIndex],
            quantity: quantityReleases[lastIndex].quantity + remaining,
          };
        } else {
          quantityReleases.push({ id: makeId("quantity-release"), quantity: remaining, date: releaseDate || chicagoDateKey() });
        }
      }
    }
    onUpdate({
      completedQuantity,
      quantityReleases,
      status: completedQuantity >= totalQuantity
        ? "Complete"
        : job.status === "Complete" ? "Shipping QC" : job.status,
    });
    setCompletedQuantityDraft(String(completedQuantity));
    notify(`Completed QTY corrected to ${completedQuantity}.`);
  }
  function addMechanicalShipment() {
    onUpdate({
      mechanicalShipments: [
        ...(job.mechanicalShipments ?? []),
        {
          id: makeId("mechanical-shipment"),
          quantity: 1,
          mechanicalTurnDays: job.assemblyTurnDays || 1,
          dockDateOverride: "",
          completed: false,
          trackingInformation: "",
        },
      ],
    });
  }
  function updateAssemblyRequirement(
    id: string,
    change: Partial<AssemblyRequirement>,
  ) {
    onUpdate({
      assemblyRequirements: (job.assemblyRequirements ?? []).map((requirement) =>
        requirement.id === id ? { ...requirement, ...change } : requirement,
      ),
    });
  }
  function addAssemblyInputJob(candidate: Job) {
    const inputLevel = jobBuildLevel(candidate) as Exclude<BuildLevel, "LRU">;
    const alreadyConfigured = (job.assemblyRequirements ?? []).some(
      (requirement) =>
        requirement.inputLevel === inputLevel &&
        requirement.pn.trim().toLowerCase() === candidate.pn.trim().toLowerCase() &&
        requirement.rev.trim().toLowerCase() === candidate.rev.trim().toLowerCase(),
    );
    onUpdate({
      linkedJobIds: Array.from(
        new Set([...(job.linkedJobIds ?? []), candidate.id]),
      ),
      assemblyRequirements: alreadyConfigured
        ? job.assemblyRequirements ?? []
        : [
            ...(job.assemblyRequirements ?? []),
            {
              id: makeId("job-requirement"),
              inputLevel,
              ksid: candidate.ksid,
              pnName: candidate.pnName,
              pn: candidate.pn,
              rev: candidate.rev,
              quantityPerAssembly: 1,
            },
          ],
    });
    notify(
      `${inputLevel} Job #${candidate.jobNumber} added to this ${buildLevel} assembly.`,
    );
  }
  function updateMechanicalShipment(id: string, change: Partial<MechanicalShipment>, statusChange?: JobStatus) {
    const mechanicalShipments = (job.mechanicalShipments ?? []).map((batch) =>
      batch.id === id ? { ...batch, ...change, ...(change.completed === false ? { workflowCompleted: (change.workflowCompleted ?? batch.workflowCompleted ?? []).filter(key => key !== "krypton-dock") } : {}) } : batch,
    );
    const completedQuantity = mechanicalShipments.filter((batch) => batch.completed).reduce((sum, batch) => sum + Number(batch.quantity || 0), 0);
    const calculatedDates = mechanicalShipmentDates({ ...job, mechanicalShipments }, jobs);
    const quantityReleases = mechanicalShipments
      .map((batch, index) => ({ batch, index }))
      .filter(({ batch }) => batch.completed)
      .map(({ batch, index }) => ({ id: `shipment-release-${batch.id}`, quantity: Number(batch.quantity || 0), date: calculatedDates[index] }));
    onUpdate({
      mechanicalShipments,
      completedQuantity,
      quantityReleases,
      ...(quantityNumber(job.quantity) > 0 && completedQuantity >= quantityNumber(job.quantity) && mechanicalShipments.every(batch => batch.completed)
        ? { status: "Complete" as JobStatus }
        : job.status === "Complete"
          ? { status: "Testing" as JobStatus, mechanicalStatusManuallySet: false, workflowCompleted: job.workflowCompleted.filter(key => key !== "krypton-dock") }
          : statusChange ? { status: statusChange, mechanicalStatusManuallySet: false }
          : change.completed === true && job.status === "Testing" && mechanicalShipments.some(batch => !batch.completed)
            ? { status: "Mechanical Assembly" as JobStatus, mechanicalStatusManuallySet: false } : {}),
    });
  }
  function removeMechanicalShipment(id: string) {
    const mechanicalShipments = (job.mechanicalShipments ?? []).filter((batch) => batch.id !== id);
    const completedQuantity = mechanicalShipments
      .filter((batch) => batch.completed)
      .reduce((sum, batch) => sum + Number(batch.quantity || 0), 0);
    const calculatedDates = mechanicalShipmentDates({ ...job, mechanicalShipments }, jobs);
    const quantityReleases = mechanicalShipments
      .map((batch, index) => ({ batch, index }))
      .filter(({ batch }) => batch.completed)
      .map(({ batch, index }) => ({ id: `shipment-release-${batch.id}`, quantity: Number(batch.quantity || 0), date: calculatedDates[index] }));
    onUpdate({
      mechanicalShipments,
      completedQuantity,
      quantityReleases,
      ...(job.status === "Complete" && completedQuantity < quantityNumber(job.quantity)
        ? { status: "Testing" as JobStatus, mechanicalStatusManuallySet: false, workflowCompleted: job.workflowCompleted.filter(key => key !== "krypton-dock") }
        : {}),
    });
    notify("Shipment batch removed.");
  }
  function addPartialDelivery(event: FormEvent) {
    event.preventDefault();
    if (!partialQty.trim() || !partialDueDate) return;
    const quantity = Math.max(0, Math.floor(Number(partialQty) || 0));
    const bookedQuantity = job.partialDeliveries.reduce(
      (sum, partial) => sum + Math.max(0, Number(partial.quantity) || 0),
      0,
    );
    const availableToBook = Math.max(0, quantityNumber(job.quantity) - bookedQuantity);
    if (!quantity) {
      notify("Enter a valid partial shipment QTY.");
      return;
    }
    if (quantity > availableToBook) {
      notify(`Only QTY ${availableToBook} remains available to book.`);
      return;
    }
    onUpdate({
      acceptedPartials: true,
      partialDeliveries: [
        ...job.partialDeliveries,
        {
          id: makeId("partial"),
          quantity: String(quantity),
          dueDate: partialDueDate,
          comments: partialComments.trim(),
          completed: false,
        },
      ],
    });
    setPartialQty("");
    setPartialDueDate("");
    setPartialComments("");
    notify("Accepted partial delivery added.");
  }

  function updatePartialCompletion(id: string, completed: boolean) {
    const partialDeliveries = job.partialDeliveries.map((partial) =>
      partial.id === id ? { ...partial, completed } : partial,
    );
    const completedQuantity = partialDeliveries
      .filter((partial) => partial.completed)
      .reduce((sum, partial) => sum + Math.max(0, Number(partial.quantity) || 0), 0);
    const allQuantityCompleted =
      quantityNumber(job.quantity) > 0 &&
      completedQuantity >= quantityNumber(job.quantity);
    const workflowCompleted = allQuantityCompleted
      ? Array.from(new Set([...job.workflowCompleted, "krypton-dock"]))
      : job.workflowCompleted.filter((item) => item !== "krypton-dock");
    onUpdate({
      partialDeliveries,
      completedQuantity,
      workflowCompleted,
      ...(allQuantityCompleted
        ? { status: "Complete" as JobStatus }
        : job.status === "Complete"
          ? { status: "Shipping QC" as JobStatus }
          : {}),
    });
    if (allQuantityCompleted) {
      notify("All project QTY completed. Krypton Dock Date is complete.");
    }
  }

  function removePartialDelivery(id: string) {
    const partialDeliveries = job.partialDeliveries.filter(
      (partial) => partial.id !== id,
    );
    const completedQuantity = partialDeliveries
      .filter((partial) => partial.completed)
      .reduce((sum, partial) => sum + Math.max(0, Number(partial.quantity) || 0), 0);
    const allQuantityCompleted =
      quantityNumber(job.quantity) > 0 &&
      completedQuantity >= quantityNumber(job.quantity);
    onUpdate({
      partialDeliveries,
      completedQuantity,
      workflowCompleted: allQuantityCompleted
        ? Array.from(new Set([...job.workflowCompleted, "krypton-dock"]))
        : job.workflowCompleted.filter((item) => item !== "krypton-dock"),
      ...(job.status === "Complete" && !allQuantityCompleted
        ? { status: "Shipping QC" as JobStatus }
        : {}),
    });
  }
  function addNote(event: FormEvent) {
    event.preventDefault();
    if (!noteText.trim()) return;
    onUpdate({
      notes: [
        {
          id: makeId("note"),
          date: noteDate,
          createdAt: new Date().toISOString(),
          text: noteText.trim(),
        },
        ...job.notes,
      ],
    });
    setNoteText("");
    notify("Note saved with timestamp.");
  }
  function startEditingNote(note: DailyNote) {
    setEditingNoteId(note.id);
    setEditingNoteText(note.text);
  }
  function saveEditedNote(noteId: string) {
    if (!editingNoteText.trim()) return;
    onUpdate({
      notes: job.notes.map((note) =>
        note.id === noteId ? { ...note, text: editingNoteText.trim() } : note,
      ),
    });
    setEditingNoteId(null);
    setEditingNoteText("");
    notify("Note updated.");
  }
  function deleteNote(noteId: string) {
    onUpdate({ notes: job.notes.filter((note) => note.id !== noteId) });
    if (editingNoteId === noteId) {
      setEditingNoteId(null);
      setEditingNoteText("");
    }
    notify("Note deleted.");
  }
  async function uploadShortages(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    setShortageScanState(
      file.type.startsWith("image/")
        ? "Scanning shortage screenshot…"
        : "Reading shortage spreadsheet…",
    );
    try {
      const items = await parseShortageFile(file);
      onUpdate({
        shortages: mergeImportedShortages(job, items),
        noShortageList: false,
        allPartsReceivedDate: "",
        status: job.status === "Kitting" ? "Waiting on Parts" : job.status,
        workflowCompleted: job.workflowCompleted.filter(
          (item) => item !== "shortage-list",
        ),
      });
      setShortageScanState(
        `${items.length} row${items.length === 1 ? "" : "s"} added. Review and complete any missing fields.`,
      );
      notify(
        `${items.length} shortage item${items.length === 1 ? "" : "s"} imported.`,
      );
    } catch {
      setShortageScanState(
        "The upload could not be read. Add the shortage rows manually below.",
      );
    }
    event.target.value = "";
  }
  function setSpecialProcess(name: string, enabled: boolean) {
    const specialProcesses = enabled
      ? Array.from(new Set([...job.specialProcesses, name]))
      : job.specialProcesses.filter((item) => item !== name);
    onUpdate({
      specialProcesses,
      specialProcessOrder: enabled
        ? Array.from(new Set([...(job.specialProcessOrder ?? job.specialProcesses), name]))
        : (job.specialProcessOrder ?? job.specialProcesses).filter(
            (item) => item !== name,
          ),
      dueDate: calculatedJobDueDate(job, { specialProcesses }),
    });
  }
  function moveSpecialProcess(name: string, direction: -1 | 1) {
    const order = orderedSpecialProcesses(job);
    const index = order.indexOf(name);
    const nextIndex = index + direction;
    if (index < 0 || nextIndex < 0 || nextIndex >= order.length) return;
    [order[index], order[nextIndex]] = [order[nextIndex], order[index]];
    onUpdate({ specialProcessOrder: order });
  }
  function setPolymericsOption(option: PolymericsOption, enabled: boolean) {
    onUpdate({
      polymericsOptions: enabled
        ? Array.from(new Set([...job.polymericsOptions, option]))
        : job.polymericsOptions.filter((item) => item !== option),
    });
  }
  return (
    <div
      className="drawer-layer"
      onMouseDown={(event) => event.target === event.currentTarget && onClose()}
    >
      <aside className={`job-drawer ${partKit ? "part-kit-drawer" : buildLevel !== "PCBA" ? "mechanical-job-drawer" : ""}`}>
        <div className="drawer-header">
          <div>
            <p className="section-kicker">
              {job.division} / {job.customer}
            </p>
            <div className="job-title-with-level">
              <h2>Job #{job.jobNumber}</h2>
              <span className={`build-level-badge ${buildLevel.toLowerCase()}`}>
                {partKit ? "Part Kit" : buildLevel}
              </span>
            </div>
            <span>
              {job.pnName} · PN {job.pn || "—"} · Rev {job.rev} · QTY {job.quantity || "—"}
            </span>
            {editingDetails && (
              <label className="header-dock-date-field">
                Krypton Dock Date
                <BufferedInput
                  type="date"
                  value={job.kryptonDockDateOverride || computedKryptonDockDate}
                  onChange={(event) =>
                    onUpdate({ kryptonDockDateOverride: event.target.value })
                  }
                  aria-label="Edit Krypton Dock Date"
                />
              </label>
            )}
          </div>
          <div className="drawer-header-actions">
            <button
              className="button small secondary"
              onClick={() =>
                void openProjectConfirmationInOutlook(familyJobs, notify)
              }
            >
              <Mail size={15} />
              Open email draft
            </button>
            <button
              className={`button small ${editingDetails ? "primary" : "secondary"}`}
              onClick={() => setEditingDetails((current) => !current)}
            >
              <Settings2 size={15} />
              {editingDetails ? "Done editing" : "Edit job details"}
            </button>
            <button
              className="icon-button"
              aria-label="Close"
              onClick={onClose}
            >
              <X />
            </button>
          </div>
        </div>
        <div className="drawer-body">
          <section className="job-summary-strip">
            <div>
              <small>KSID</small>
              <strong>{job.ksid}</strong>
            </div>
            <div>
              <small>PO#</small>
              <strong>{job.poNumber || "—"}</strong>
            </div>
            <div>
              <small>Quote#</small>
              <strong>{job.quoteNumber || "—"}</strong>
            </div>
          </section>
          {editingDetails ? (
            <section className="full-job-details editable-job-details">
              <label>
                Business Section
                <select
                  value={job.division}
                  onChange={(event) =>
                    onUpdate({ division: event.target.value as Division })
                  }
                >
                  <option>Commercial</option>
                  <option>Aerospace</option>
                </select>
              </label>
              <label>
                Customer Folder
                <BufferedInput
                  value={job.customer}
                  onChange={(event) =>
                    onUpdate({ customer: event.target.value })
                  }
                />
              </label>
              <label>
                Job #
                <BufferedInput
                  value={job.jobNumber}
                  onChange={(event) =>
                    onUpdate({ jobNumber: event.target.value })
                  }
                />
              </label>
              <label>
                KSID
                <BufferedInput
                  value={job.ksid}
                  onChange={(event) => onUpdate({ ksid: event.target.value })}
                />
              </label>
              <label>
                PN Name
                <BufferedInput
                  value={job.pnName}
                  onChange={(event) => onUpdate({ pnName: event.target.value })}
                />
              </label>
              <label>
                PN
                <BufferedInput
                  value={job.pn}
                  onChange={(event) => onUpdate({ pn: event.target.value })}
                />
              </label>
              <label>
                Revision
                <BufferedInput
                  value={job.rev}
                  onChange={(event) => onUpdate({ rev: event.target.value })}
                />
              </label>
              <label>
                QTY
                <BufferedInput
                  inputMode="numeric"
                  value={job.quantity}
                  onChange={(event) => onUpdate({ quantity: event.target.value })}
                />
              </label>
              <label>
                Project Type
                <select
                  value={job.projectType}
                  onChange={(event) =>
                    onUpdate({ projectType: event.target.value as ProjectType })
                  }
                >
                  {projectTypes.filter(type => partKit ? type === "Part Kit" : type !== "Part Kit").map((type) => (
                    <option key={type}>{type}</option>
                  ))}
                </select>
              </label>
              <label>
                Contact
                <BufferedInput
                  value={job.contact}
                  onChange={(event) =>
                    onUpdate({ contact: event.target.value })
                  }
                />
              </label>
              <label>
                PO#
                <BufferedInput
                  value={job.poNumber}
                  onChange={(event) =>
                    onUpdate({ poNumber: event.target.value })
                  }
                />
              </label>
              <label>
                Quote#
                <BufferedInput
                  value={job.quoteNumber}
                  onChange={(event) =>
                    onUpdate({ quoteNumber: event.target.value })
                  }
                />
              </label>
              <label>
                Customer Due Date
                <BufferedInput
                  type="date"
                  value={job.customerDueDate}
                  onChange={(event) =>
                    onUpdate({ customerDueDate: event.target.value })
                  }
                />
              </label>
            </section>
          ) : (
            <section className="full-job-details">
              <div>
                <small>Business Section</small>
                <strong>{job.division}</strong>
              </div>
              <div>
                <small>Customer Folder</small>
                <strong>{job.customer}</strong>
              </div>
              <div>
                <small>Contact</small>
                <strong>{job.contact}</strong>
              </div>
              <div>
                <small>Project Type</small>
                <strong>{job.projectType}</strong>
              </div>
              <div>
                <small>PN Name</small>
                <strong>{job.pnName}</strong>
              </div>
              <div>
                <small>PN</small>
                <strong>{job.pn || "—"}</strong>
              </div>
              <div>
                <small>Revision</small>
                <strong>{job.rev}</strong>
              </div>
              <div>
                <small>QTY</small>
                <strong>{job.quantity || "—"}</strong>
              </div>
              <div>
                <small>Calculated Due Date</small>
                <strong>{dateLabel(job.dueDate)}</strong>
              </div>
              <div>
                <small>Customer Due Date</small>
                <strong>{dateLabel(job.customerDueDate)}</strong>
              </div>
            </section>
          )}
          {editingDetails && buildLevel !== "PCBA" && (
            <section className="existing-job-link-editor">
              <div>
                <strong>
                  Add missed {buildLevel === "CCA" ? "PCBA" : "CCA / PCBA"} jobs
                </strong>
                <small>
                  Only unlinked jobs in this same Customer Sub-Category / Folder
                  and Business Section are shown.
                </small>
              </div>
              {additionalAssemblyInputJobs.length ? (
                <div className="existing-job-link-list">
                  {additionalAssemblyInputJobs.map((candidate) => (
                    <div key={candidate.id}>
                      <span>
                        <strong>
                          {jobBuildLevel(candidate)} Job #{candidate.jobNumber}
                        </strong>
                        <small>
                          {candidate.ksid || "No KSID"} · {candidate.pnName || candidate.pn}
                        </small>
                      </span>
                      <button
                        type="button"
                        className="button secondary small"
                        onClick={() => addAssemblyInputJob(candidate)}
                      >
                        <Plus size={14} /> Add job
                      </button>
                    </div>
                  ))}
                </div>
              ) : (
                <em>Every eligible job in this customer folder is already linked.</em>
              )}
            </section>
          )}
          {(buildLevel !== "PCBA" || familyJobs.length > 1) && <section className="drawer-section assembly-structure-section">
            <details open={familyJobs.length > 1}>
              <summary>
                <span>
                  <strong>Assembly Structure</strong>
                  <small>{familyJobs.length} explicitly linked job{familyJobs.length === 1 ? "" : "s"}</small>
                </span>
                <ChevronDown size={18} />
              </summary>
              <div className="family-flow-list">
                {(["PCBA", "CCA", "LRU"] as BuildLevel[]).map((level) => {
                  const levelJobs = familyJobs.filter(
                    (candidate) => jobBuildLevel(candidate) === level,
                  );
                  if (!levelJobs.length) return null;
                  return (
                    <div className="family-level" key={level}>
                      <span className={`build-level-badge ${level.toLowerCase()}`}>{level}</span>
                      <div>
                        {levelJobs.map((candidate) => (
                          <button
                            type="button"
                            className={candidate.id === job.id ? "current" : ""}
                            key={candidate.id}
                            onClick={() => candidate.id !== job.id && onOpen(candidate.id)}
                          >
                            <span>
                              <strong>Job #{candidate.jobNumber}</strong>
                              <small>{candidate.pn} · Rev {candidate.rev} · QTY {candidate.quantity}</small>
                            </span>
                            <em className={`production-status ${statusClass(candidate.status)}`}>{candidate.status}</em>
                            {candidate.id !== job.id && <ChevronRight size={16} />}
                          </button>
                        ))}
                      </div>
                    </div>
                  );
                })}
              </div>
              {buildLevel !== "PCBA" && (
                <div className="assembly-input-progress">
                  <div>
                    <strong>{assemblyRecipe?.name ?? `${buildLevel} saved configuration`}</strong>
                    <small>Required quantities are multiplied by this job&apos;s QTY {job.quantity || "1"}.</small>
                  </div>
                  {requirementProgress.map((item) => (
                    <div className={item.complete ? "complete" : "waiting"} key={item.requirement.id}>
                      <span>{item.requirement.inputLevel} {item.requirement.pn}{item.requirement.rev ? ` Rev ${item.requirement.rev}` : ""}</span>
                      <strong>{item.available} / {item.required}</strong>
                      <small>
                        {item.totalAvailable} completed · {item.allocatedElsewhere} reserved by other jobs
                      </small>
                      {item.complete ? <CheckCircle2 size={16} /> : <Clock3 size={16} />}
                    </div>
                  ))}
                </div>
              )}
            </details>
          </section>}
          <section className="drawer-section">
            <div className="drawer-section-title">
              <h3>Production status</h3>
              <em className={`production-status ${statusClass(job.status)}`}>
                {job.status}
              </em>
            </div>
            <label className="drawer-field">
              Status filter value
              <select
                value={job.status}
                disabled={partKit && job.status === "Complete"}
                onChange={(event) => {
                  const status = event.target.value as JobStatus;
                  onUpdate({
                    status,
                    ...(buildLevel !== "PCBA" ? { mechanicalStatusManuallySet: true } : {}),
                    ...(buildLevel !== "PCBA" && status === "Mechanical Assembly"
                      ? {
                          mechanicalAssemblyStartDate:
                            job.mechanicalAssemblyStartDate || chicagoDateKey(),
                        }
                      : {}),
                    ...(status === "TH ASSY"
                      ? {
                          workflowCompleted: Array.from(
                            new Set([...job.workflowCompleted, "smt"]),
                          ),
                        }
                      : {}),
                  });
                }}
              >
                {Array.from(new Set([
                  ...(partKit ? ["Waiting on Parts", "On Hold", ...(job.status === "Complete" ? ["Complete"] : [])] : buildLevel !== "PCBA" ? mechanicalJobStatuses : jobStatuses),
                  ...(buildLevel === "PCBA" ? orderedSpecialProcesses(job) : []).map((process) =>
                    specialProcessLabel(job, process),
                  ),
                ])).map((item) => (
                  <option key={item}>{item}</option>
                ))}
              </select>
            </label>
            {!partKit && buildLevel === "PCBA" && linkedMechanicalJobs.length > 0 ? (
              <div className="quantity-release-panel">
                <div className="quantity-summary-grid">
                  <div><small>Total QTY</small><strong>{job.quantity || "0"}</strong></div>
                  <div className="completed-quantity-card">
                    <small>Completed QTY</small>
                    <BufferedInput
                      aria-label="Edit completed quantity"
                      className={completedQuantityDraft === "" ? "missing-input" : ""}
                      type="text"
                      inputMode="numeric"
                      value={completedQuantityDraft}
                      onChange={(event) => setCompletedQuantityDraft(event.target.value.replace(/[^0-9]/g, ""))}
                      onBlur={saveCompletedQuantity}
                      onKeyDown={(event) => {
                        if (event.key === "Enter") event.currentTarget.blur();
                      }}
                    />
                  </div>
                  <div><small>Remaining QTY</small><strong>{remainingQuantity}</strong></div>
                </div>
                <form className="completed-quantity-options" onSubmit={submitQuantityRelease}>
                  <label>Completed QTY to release<BufferedInput className={!releaseQuantity ? "missing-input" : ""} type="text" inputMode="numeric" value={releaseQuantity} onChange={(event) => setReleaseQuantity(event.target.value.replace(/[^0-9]/g, ""))} placeholder="Enter QTY" /></label>
                  <label>Release date<BufferedInput type="date" value={releaseDate} onChange={(event) => setReleaseDate(event.target.value)} /></label>
                  <button className="button primary small" type="submit" disabled={remainingQuantity === 0}>Submit release</button>
                </form>
                {(job.quantityReleases ?? []).length > 0 && (
                  <div className="release-history">
                    {(job.quantityReleases ?? []).map((release) => <span key={release.id}>QTY {release.quantity} released {dateLabel(release.date)}</span>)}
                  </div>
                )}
              </div>
            ) : buildLevel !== "PCBA" ? (
              <div className="mechanical-production-panel">
                <div className="status-assembly-config">
                  <div className="status-config-heading">
                    <div>
                      <strong>{buildLevel} Assembly Config</strong>
                      <small>Set the input QTY needed to build QTY 1 {buildLevel}. PN# and REV come from the linked {buildLevel === "CCA" ? "PCBA" : "CCA"} jobs.</small>
                    </div>
                  </div>
                  {requirementProgress.map((item) => (
                    <div className="status-config-row" key={item.requirement.id}>
                      <div>
                        <small>{item.requirement.inputLevel} PN# / REV</small>
                        <strong>{item.requirement.pn} · Rev {item.requirement.rev || "—"}</strong>
                      </div>
                      <label>
                        QTY needed for 1 {buildLevel}
                        <BufferedInput
                          className={item.requirement.quantityPerAssembly === "" ? "missing-input" : ""}
                          type="text"
                          inputMode="numeric"
                          value={item.requirement.quantityPerAssembly}
                          onChange={(event) =>
                            updateAssemblyRequirement(item.requirement.id, {
                              quantityPerAssembly: event.target.value === "" ? "" : Math.max(1, Number(event.target.value) || 1),
                            })
                          }
                        />
                      </label>
                      <div>
                        <small>Available for this job</small>
                        <strong>{item.available}</strong>
                      </div>
                    </div>
                  ))}
                  {!requirementProgress.length && (
                    <p>No linked input jobs are configured for this mechanical job.</p>
                  )}
                  <div className="assembly-availability-banner">
                    <span><small>Currently buildable</small><strong>{buildableQuantity} {buildLevel}{buildableQuantity === 1 ? "" : "s"}</strong></span>
                    <span><small>Scheduled</small><strong>{scheduledQuantity}</strong></span>
                    <span><small>Completed / shipped</small><strong>{completedShipmentQuantity}</strong></span>
                  </div>
                  <div className="shared-input-crosscheck">
                    {requirementProgress.map((item) => (
                      <div
                        className={item.complete ? "supported" : "unsupported"}
                        key={`crosscheck-${item.requirement.id}`}
                      >
                        <span>
                          {item.complete ? (
                            <CheckCircle2 size={17} />
                          ) : (
                            <AlertTriangle size={17} />
                          )}
                          <strong>
                            {item.complete
                              ? "Configuration quantity supported"
                              : `Not enough ${item.requirement.inputLevel} quantity`}
                          </strong>
                        </span>
                        <div>
                          <span>
                            <small>Completed supply</small>
                            <strong>{item.totalAvailable}</strong>
                          </span>
                          <span>
                            <small>Other linked jobs</small>
                            <strong>{item.allocatedElsewhere}</strong>
                          </span>
                          <span>
                            <small>This job requires</small>
                            <strong>{item.required}</strong>
                          </span>
                          <span>
                            <small>Remaining after all jobs</small>
                            <strong>{item.remainingAfterAll}</strong>
                          </span>
                        </div>
                        {!item.complete && (
                          <small>
                            Short by {item.shortage} {item.requirement.inputLevel} for the planned QTY {job.quantity || "0"}.
                          </small>
                        )}
                      </div>
                    ))}
                  </div>
                </div>
                <div className="shipment-schedule-title">
                  <div><strong>Split shipment schedule</strong><small>Each batch uses its own Mechanical Turn Time. Later dock dates start from the prior batch. The workflow follows the earliest unfinished shipment.</small></div>
                  <button type="button" className="button secondary small" onClick={addMechanicalShipment}><Plus size={15} /> Add shipment</button>
                </div>
                <div className="mechanical-shipment-list">
                  {(job.mechanicalShipments ?? []).map((batch, index) => {
                    const cumulative = (job.mechanicalShipments ?? []).slice(0, index + 1).reduce((sum, item) => sum + Number(item.quantity || 0), 0);
                    const possible = batch.quantity !== "" && cumulative <= buildableQuantity;
                    return (
                      <div className={`mechanical-shipment-row ${possible ? "possible" : "not-possible"}`} key={batch.id}>
                        <div className="shipment-heading"><strong>Shipment {index + 1}</strong><button type="button" className="shipment-remove" onClick={() => removeMechanicalShipment(batch.id)} aria-label={`Remove shipment ${index + 1}`}><Trash2 size={16} /> Remove</button></div>
                        <label>QTY<BufferedInput className={batch.quantity === "" ? "missing-input" : ""} type="text" inputMode="numeric" value={batch.quantity} onChange={(event) => updateMechanicalShipment(batch.id, { quantity: event.target.value === "" ? "" : Math.max(1, Number(event.target.value) || 1) })} /></label>
                        <label>MECH Turn Time<BufferedInput type="text" inputMode="numeric" value={batch.mechanicalTurnDays} onChange={(event) => updateMechanicalShipment(batch.id, { mechanicalTurnDays: Math.max(0, Number(event.target.value.replace(/[^0-9]/g, "")) || 0) })} /></label>
                        <label>Calculated Dock Date<BufferedInput type="date" value={shipmentDates[index] ?? ""} onChange={(event) => updateMechanicalShipment(batch.id, { dockDateOverride: event.target.value })} /></label>
                        <label className="shipment-tracking">Tracking information<BufferedInput value={batch.trackingInformation} onChange={(event) => updateMechanicalShipment(batch.id, { trackingInformation: event.target.value })} /></label>
                        <label className="shipment-complete"><BufferedInput type="checkbox" checked={batch.completed} onChange={(event) => updateMechanicalShipment(batch.id, { completed: event.target.checked })} /> Completed Shipment</label>
                      </div>
                    );
                  })}
                  {!(job.mechanicalShipments ?? []).length && <p>No shipment batches scheduled yet.</p>}
                </div>
              </div>
            ) : null}
            {!partKit && buildLevel === "PCBA" && linkedMechanicalJobs.length === 0 && <label className="accepted-partials-toggle">
              <BufferedInput
                type="checkbox"
                checked={job.acceptedPartials}
                onChange={(event) =>
                  onUpdate({ acceptedPartials: event.target.checked })
                }
              />
              <span>
                <strong>Accepted Partials</strong>
              </span>
            </label>}
            {!partKit && buildLevel === "PCBA" && linkedMechanicalJobs.length === 0 && job.acceptedPartials && (
              <div className="partial-deliveries">
                <div className="partial-quantity-summary" aria-live="polite">
                  <span><small>Project QTY</small><strong>{quantityNumber(job.quantity)}</strong></span>
                  <span><small>Booked</small><strong>{job.partialDeliveries.reduce((sum, partial) => sum + Math.max(0, Number(partial.quantity) || 0), 0)}</strong></span>
                  <span><small>Completed</small><strong>{job.partialDeliveries.filter((partial) => partial.completed).reduce((sum, partial) => sum + Math.max(0, Number(partial.quantity) || 0), 0)}</strong></span>
                  <span><small>Left to book</small><strong>{Math.max(0, quantityNumber(job.quantity) - job.partialDeliveries.reduce((sum, partial) => sum + Math.max(0, Number(partial.quantity) || 0), 0))}</strong></span>
                </div>
                <form className="partial-delivery-form" onSubmit={addPartialDelivery}>
                  <label>
                    QTY
                    <BufferedInput
                      value={partialQty}
                      onChange={(event) => setPartialQty(event.target.value)}
                      placeholder="Quantity"
                      required
                    />
                  </label>
                  <label>
                    Due Date
                    <BufferedInput
                      type="date"
                      value={partialDueDate}
                      onChange={(event) => setPartialDueDate(event.target.value)}
                      required
                    />
                  </label>
                  <label className="partial-comments">
                    Comments
                    <BufferedInput
                      value={partialComments}
                      onChange={(event) => setPartialComments(event.target.value)}
                      placeholder="Customer approval or delivery details"
                    />
                  </label>
                  <button className="button primary small">
                    <Plus size={15} /> Add partial
                  </button>
                </form>
                {job.partialDeliveries.map((partial) => (
                  <div className="partial-delivery-row" key={partial.id}>
                    <strong>QTY {partial.quantity}</strong>
                    <span>{dateLabel(partial.dueDate)}</span>
                    <span>{partial.comments || "No comments"}</span>
                    <label className="partial-complete-toggle">
                      <BufferedInput
                        type="checkbox"
                        checked={partial.completed}
                        onChange={(event) => updatePartialCompletion(partial.id, event.target.checked)}
                      />
                      Completed
                    </label>
                    <button
                      className="icon-button"
                      aria-label="Delete partial delivery"
                      onClick={() => removePartialDelivery(partial.id)}
                    >
                      <Trash2 size={15} />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </section>
          <section className="drawer-section">
            <h3>Workflow timeline</h3>
            <div className="milestone-list">
              {milestones.map((milestone, index) => (
                <article key={hasMechanicalShipments && buildLevel !== "PCBA" && milestone.key !== "assembly-inputs" && milestone.key !== "shortage-list" ? `${activeMechanicalShipment?.batch.id ?? "finished"}-${milestone.key}` : milestone.name} className={milestone.done ? "done" : ""}>
                  <button
                    className="milestone-node"
                    aria-label={`${milestone.done ? "Reopen" : "Complete"} ${milestone.name}`}
                    onClick={() => toggleMilestone(milestone.key)}
                    disabled={milestone.locked}
                    title={milestone.locked ? "Completed automatically from linked jobs" : "Check off this workflow step manually"}
                  >
                    {milestone.done ? <Check size={13} /> : index + 1}
                  </button>
                  <div>
                    <strong>{milestone.name}</strong>
                    <small>{milestone.rule}</small>
                  </div>
                  {milestone.checkOnly ? (
                    <span className="manual-check-label">
                      {milestone.locked ? "Automatic check" : "Manual check only"}
                    </span>
                  ) : (
                    <span
                      className={
                        milestone.date && daysUntil(milestone.date) < 0
                          ? "urgent"
                          : ""
                      }
                    >
                      <strong>{dateLabel(milestone.date)}</strong>
                      <small>
                        {milestone.done
                          ? "Completed"
                          : milestone.date
                          ? dueCopy(milestone.date)
                          : "Waiting for required dates"}
                      </small>
                    </span>
                  )}
                  {milestone.key === "krypton-dock" && (!hasMechanicalShipments || activeMechanicalShipment || buildLevel === "PCBA") && (
                    <div className="krypton-dock-controls">
                      <label className="tracking-information-field">
                        Tracking Information
                        <BufferedInput
                          value={buildLevel !== "PCBA" && hasMechanicalShipments ? activeMechanicalShipment?.batch.trackingInformation ?? "" : job.trackingInformation ?? ""}
                          onChange={(event) => updateTrackingInformation(event.target.value)}
                          placeholder="Carrier, tracking number, or shipment details"
                        />
                      </label>
                    </div>
                  )}
                </article>
              ))}
            </div>
            <div className="workflow-inputs">
              <label>
                Project creation date
                <BufferedInput
                  type="date"
                  value={job.createdDate}
                  onChange={(event) => {
                    const change = { createdDate: event.target.value };
                    onUpdate({
                      ...change,
                      dueDate: calculatedJobDueDate(job, change),
                    });
                  }}
                />
              </label>
              <label>
                Customer due date
                <BufferedInput
                  type="date"
                  value={job.customerDueDate}
                  onChange={(event) =>
                    onUpdate({ customerDueDate: event.target.value })
                  }
                />
              </label>
              {!partKit && buildLevel === "PCBA" && (
                <label>
                  Fabrication turn days
                  <BufferedInput
                    type="number"
                    min="0"
                    value={job.fabricationTurnDays}
                    onChange={(event) => {
                      const change = {
                        fabricationTurnDays: Number(event.target.value),
                      };
                      onUpdate({
                        ...change,
                        dueDate: calculatedJobDueDate(job, change),
                      });
                    }}
                  />
                </label>
              )}
              {!partKit && (buildLevel === "PCBA" || !hasMechanicalShipments) && <label>
                {buildLevel === "PCBA" ? "Assembly turn days" : "Mechanical assembly turn days (no split shipments scheduled)"}
                <BufferedInput
                  type="number"
                  min="0"
                  value={job.assemblyTurnDays}
                  onChange={(event) => {
                    const change = {
                      assemblyTurnDays: Number(event.target.value),
                    };
                    onUpdate({
                      ...change,
                      dueDate: calculatedJobDueDate(job, change),
                    });
                  }}
                />
              </label>}
              {!partKit && buildLevel === "PCBA" && (
                <label>
                  SMT days
                  <select
                    value={job.smtDays}
                    onChange={(event) =>
                      onUpdate({ smtDays: Number(event.target.value) })
                    }
                  >
                    {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((day) => (
                      <option key={day} value={day}>
                        {day}
                      </option>
                    ))}
                  </select>
                </label>
              )}
            </div>
            {!partKit && buildLevel === "PCBA" && (
            <div className="pcb-dock-subsection">
              <div>
                <p className="section-kicker">Fabrication sub-section</p>
                <h4>PCB Dock Tracking</h4>
                <small>
                  Add the expected PCB date. Arrival confirmation appears once
                  the date is set.
                </small>
              </div>
              <label className="pcb-dock-date">
                PCB Dock Date
                <BufferedInput
                  type="date"
                  value={job.pcbDockDate}
                  onChange={(event) => {
                    const pcbDockDate = event.target.value;
                    onUpdate({
                      pcbDockDate,
                      pcbArrived: pcbDockDate ? job.pcbArrived : false,
                      workflowCompleted: pcbDockDate
                        ? job.workflowCompleted
                        : job.workflowCompleted.filter(
                            (item) => item !== "pcb-arrived",
                          ),
                    });
                  }}
                />
              </label>
              {job.pcbDockDate && (
                <label className="pcb-arrival-toggle">
                  <BufferedInput
                    type="checkbox"
                    checked={job.pcbArrived}
                    onChange={(event) => {
                      const pcbArrived = event.target.checked;
                      const nextJob = { ...job, pcbArrived };
                      onUpdate({
                        pcbArrived,
                        status:
                          pcbArrived && pcbaReadyForKitting(nextJob)
                            ? "Kitting"
                            : !pcbArrived && job.status === "Kitting"
                              ? "Waiting on Parts"
                              : job.status,
                        workflowCompleted: pcbArrived
                          ? Array.from(
                              new Set([
                                ...job.workflowCompleted,
                                "pcb-arrived",
                              ]),
                            )
                          : job.workflowCompleted.filter(
                              (item) => item !== "pcb-arrived",
                            ),
                      });
                    }}
                  />
                  <span>
                    <strong>PCB Arrived</strong>
                    <small>Check this when the boards are received.</small>
                  </span>
                </label>
              )}
              {job.pcbDockDate &&
                !job.pcbArrived &&
                daysUntil(job.pcbDockDate) < 0 && (
                  <div className="pcb-overdue-alert">
                    <AlertTriangle size={18} />
                    <span>
                      <strong>PCB arrival is overdue</strong>
                      <small>
                        Dock date was {dateLabel(job.pcbDockDate)}. Confirm the
                        arrival when the boards are received.
                      </small>
                    </span>
                  </div>
                )}
            </div>
            )}
          </section>
          {!partKit && buildLevel === "PCBA" && (
          <section className="drawer-section">
            <div className="drawer-section-title">
              <h3>Special processes</h3>
            </div>
            <div className="process-toggle-grid">
              {["Polymerics", "External Testing", "FAI Report", "Other"].map(
                (process) => (
                  <label key={process}>
                    <BufferedInput
                      type="checkbox"
                      checked={job.specialProcesses.includes(process)}
                      onChange={(event) =>
                        setSpecialProcess(process, event.target.checked)
                      }
                    />
                    {process === "Other" ? "Others" : process}
                  </label>
                ),
              )}
            </div>
            <p className="process-summary">
              {job.specialProcesses.length
                ? job.specialProcesses
                    .map((process) =>
                      process === "Other" && job.otherSpecialProcess
                        ? `Other: ${job.otherSpecialProcess}`
                        : process,
                    )
                    .join(" · ")
                : "None"}
            </p>
            {orderedSpecialProcesses(job).length > 1 && (
              <div className="special-process-order-editor">
                <span>Workflow order</span>
                {orderedSpecialProcesses(job).map((process, index, order) => (
                  <div key={process}>
                    <strong>{index + 1}. {specialProcessLabel(job, process)}</strong>
                    <span>
                      <button
                        type="button"
                        className="icon-button"
                        disabled={index === 0}
                        onClick={() => moveSpecialProcess(process, -1)}
                        aria-label={`Move ${specialProcessLabel(job, process)} earlier`}
                      >
                        <ChevronUp size={16} />
                      </button>
                      <button
                        type="button"
                        className="icon-button"
                        disabled={index === order.length - 1}
                        onClick={() => moveSpecialProcess(process, 1)}
                        aria-label={`Move ${specialProcessLabel(job, process)} later`}
                      >
                        <ChevronDown size={16} />
                      </button>
                    </span>
                  </div>
                ))}
              </div>
            )}
            {job.specialProcesses.includes("Polymerics") && (
              <div className="polymerics-options process-option-editor">
                <span>Polymerics requirements</span>
                {polymericsOptions.map((item) => (
                  <label key={item}>
                    <BufferedInput
                      type="checkbox"
                      checked={job.polymericsOptions.includes(item)}
                      onChange={(event) =>
                        setPolymericsOption(item, event.target.checked)
                      }
                    />
                    {item}
                  </label>
                ))}
              </div>
            )}
            {job.specialProcesses.includes("Other") && (
              <label className="drawer-field other-process-input">
                Other special process
                <BufferedInput
                  value={job.otherSpecialProcess}
                  onChange={(event) =>
                    onUpdate({ otherSpecialProcess: event.target.value })
                  }
                  placeholder="Describe the required process"
                />
              </label>
            )}
            <div className="special-turn-editors">
              {job.specialProcesses.includes("Polymerics") && (
                <label>
                  Polymerics Turn Time
                  <BufferedInput
                    type="number"
                    min="0"
                    value={job.polymericsTurnDays}
                    onChange={(event) => {
                      const change = {
                        polymericsTurnDays: Number(event.target.value),
                      };
                      onUpdate({
                        ...change,
                        dueDate: calculatedJobDueDate(job, change),
                      });
                    }}
                  />{" "}
                  business days
                </label>
              )}
              {job.specialProcesses.includes("External Testing") && (
                <label>
                  External Testing Turn Time
                  <BufferedInput
                    type="number"
                    min="0"
                    value={job.externalTestingTurnDays}
                    onChange={(event) => {
                      const change = {
                        externalTestingTurnDays: Number(event.target.value),
                      };
                      onUpdate({
                        ...change,
                        dueDate: calculatedJobDueDate(job, change),
                      });
                    }}
                  />{" "}
                  business days
                </label>
              )}
              {job.specialProcesses.includes("FAI Report") && <label>FAI Report Turn Time
                <BufferedInput type="number" min="0" value={job.faiReportTurnDays ?? 0} onChange={event => {
                  const change = {faiReportTurnDays: Math.max(0, Number(event.target.value) || 0)};
                  onUpdate({...change, dueDate: calculatedJobDueDate(job, change)});
                }} /> business days
              </label>}
              {job.specialProcesses.includes("Other") && (
                <label>
                  Other Process Turn Time
                  <BufferedInput
                    type="number"
                    min="0"
                    value={job.otherSpecialProcessTurnDays}
                    onChange={(event) => {
                      const change = {
                        otherSpecialProcessTurnDays: Number(event.target.value),
                      };
                      onUpdate({
                        ...change,
                        dueDate: calculatedJobDueDate(job, change),
                      });
                    }}
                  />{" "}
                  business days
                </label>
              )}
            </div>
          </section>
          )}
          <section className="drawer-section workflow-shortage-section">
            <div className="drawer-section-title">
              <h3>Shortage list</h3>
              <button
                className="button secondary small"
                disabled={job.noShortageList}
                onClick={() => shortageUploadRef.current?.click()}
              >
                <Upload size={15} /> Upload Excel or photo
              </button>
            </div>
            <p className="muted shortage-header-help">
              Each spreadsheet or screenshot row becomes one shortage item.
              Recognized headers are KS Part No., Manufacturer Part No.,
              Shortage QTY, and Due Date. PCB and green received rows are
              skipped.
            </p>
            <BufferedInput
              ref={shortageUploadRef}
              type="file"
              accept=".xlsx,.xls,.csv,image/*"
              hidden
              onChange={uploadShortages}
            />
            {shortageScanState && (
              <div className="scan-message">
                <ImageIcon size={16} /> {shortageScanState}
              </div>
            )}
            <ShortageEditor job={job} jobs={jobs} onUpdate={onUpdate} notify={notify} />
          </section>
          <section className="drawer-section">
            <h3>Notes</h3>
            <form className="drawer-note-form" onSubmit={addNote}>
              <BufferedInput
                type="date"
                value={noteDate}
                onChange={(event) => setNoteDate(event.target.value)}
                required
              />
              <BufferedTextarea
                rows={3}
                value={noteText}
                onChange={(event) => setNoteText(event.target.value)}
                placeholder="Add a project note…"
              />
              <button className="button primary small">
                <Plus size={15} /> Add note
              </button>
            </form>
            <div className="job-follow-up-controls">
              <div>
                <strong>Action Item Follow-Up Schedule</strong>
                <small>
                  Classify this job so its action items return to the main list
                  every Monday or every three days.
                </small>
              </div>
              {(["weekly", "three-day"] as FollowUpCadence[]).map((mode) => {
                const selected = job.followUpCadence === mode;
                return (
                  <button
                    type="button"
                    className={`button small ${selected ? "primary" : "secondary"}`}
                    aria-pressed={selected}
                    key={mode}
                    onClick={() => {
                      if (selected) {
                        onUpdate({
                          followUpCadence: "",
                          actionDeferralMode: "",
                          actionDeferredUntil: "",
                        });
                        notify("Recurring follow-up classification removed.");
                        return;
                      }
                      const until = followUpDate(mode);
                      onUpdate({
                        followUpCadence: mode,
                        actionDeferralMode: mode,
                        actionDeferredUntil: until,
                      });
                      notify(
                        mode === "weekly"
                          ? `Weekly Follow-Up enabled. Current action items return Monday, ${dateLabel(until)}.`
                          : `3-Day Follow-Up enabled. Current action items return ${dateLabel(until)}.`,
                      );
                    }}
                  >
                    {mode === "weekly" ? "Weekly Follow Ups" : "3 Day Follow Up"}
                  </button>
                );
              })}
            </div>
            <div className="drawer-note-history">
              {[...job.notes]
                .sort((a, b) =>
                  `${b.date}${b.createdAt}`.localeCompare(
                    `${a.date}${a.createdAt}`,
                  ),
                )
                .map((note) => (
                  <article key={note.id}>
                    <div className="note-calendar" aria-label={dateLabel(note.date)}>
                      <span>{calendarDateParts(note.date).month}</span>
                      <strong>{calendarDateParts(note.date).day}</strong>
                    </div>
                    <div className="note-copy">
                      {editingNoteId === note.id ? (
                        <>
                          <BufferedTextarea
                            rows={3}
                            value={editingNoteText}
                            onChange={(event) =>
                              setEditingNoteText(event.target.value)
                            }
                          />
                          <div className="note-edit-actions">
                            <button
                              className="button primary small"
                              onClick={() => saveEditedNote(note.id)}
                            >
                              Save
                            </button>
                            <button
                              className="button ghost small"
                              onClick={() => {
                                setEditingNoteId(null);
                                setEditingNoteText("");
                              }}
                            >
                              Cancel
                            </button>
                          </div>
                        </>
                      ) : (
                        <>
                          <p>{note.text}</p>
                          <span className="note-timestamp">
                            {dateLabel(note.date)} ·{" "}
                            {new Date(note.createdAt).toLocaleTimeString(
                              "en-US",
                              { hour: "numeric", minute: "2-digit" },
                            )}
                          </span>
                        </>
                      )}
                    </div>
                    <div className="note-actions">
                      <button
                        className="button ghost small"
                        onClick={() => startEditingNote(note)}
                      >
                        Edit
                      </button>
                      <button
                        className="icon-button"
                        aria-label="Delete note"
                        onClick={() => deleteNote(note.id)}
                      >
                        <Trash2 size={15} />
                      </button>
                    </div>
                  </article>
                ))}
            </div>
          </section>
        </div>
        <div className="drawer-footer">
          <span>
            {job.projectType} · Contact: {job.contact}
          </span>
          <button className="button danger-button" onClick={onDelete}>
            <Trash2 size={15} /> Delete job
          </button>
        </div>
      </aside>
    </div>
  );
}
