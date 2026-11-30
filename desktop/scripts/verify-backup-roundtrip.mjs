import assert from "node:assert/strict";
import fs from "node:fs";
import { transformWithOxc } from "vite";
import XLSX from "xlsx";

const source = fs.readFileSync("src/backup.ts", "utf8");
const { code } = await transformWithOxc(source, "src/backup.ts");
const backup = await import(
  `data:text/javascript;base64,${Buffer.from(code).toString("base64")}`
);

const longText = `Long job note ${"0123456789".repeat(4_200)} 🚀 complete`;
const records = [
  ["Backup Info", "Krypton Solutions OOR", { format: "krypton-solutions-oor-backup", version: 2 }],
  ["Job", "job-1", { id: "job-1", notes: [{ id: "note-1", text: longText }] }],
  ["Assembly Recipe", "recipe-1", { id: "recipe-1", requirements: [{ pn: "PN-100" }] }],
  ["Customer Organization Folder", "folder-1", { id: "folder-1", customers: ["Customer A"] }],
  ["Weekly Actions", "2026-11-23", { current: { days: [{ tasks: [{ text: "Task A" }] }] }, archives: [] }],
  ["Meeting Notes", "All Meeting Notes", [{ id: "meeting-1", text: "Meeting A" }]],
];
const rows = records.flatMap(([type, id, value]) =>
  backup.backupWorkbookRows(type, id, value),
);
assert(rows.every((row) => row.Payload.length <= backup.BACKUP_PAYLOAD_CELL_LIMIT));
assert(rows.filter((row) => row["Record ID"] === "job-1").length > 1);

const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(
  workbook,
  XLSX.utils.json_to_sheet(rows),
  "Complete Backup",
);
const reopened = XLSX.read(
  XLSX.write(workbook, { type: "buffer", bookType: "xlsx" }),
);
const reopenedRows = XLSX.utils.sheet_to_json(
  reopened.Sheets["Complete Backup"],
  { defval: "" },
);
const assembled = backup.assembleBackupRecords(reopenedRows);
assert.deepEqual(
  assembled.map((record) => [record.type, record.id, JSON.parse(record.payload)]),
  records,
);

const versionOneRows = records.map(([type, id, value]) => ({
  "Record Type": type,
  "Record ID": id,
  Payload: JSON.stringify(value),
}));
assert.deepEqual(
  backup
    .assembleBackupRecords(versionOneRows)
    .map((record) => JSON.parse(record.payload)),
  records.map((record) => record[2]),
);

const incompleteRows = rows.filter(
  (row) => !(row["Record ID"] === "job-1" && row["Payload Part"] === 2),
);
assert.throws(
  () => backup.assembleBackupRecords(incompleteRows),
  /Incomplete backup record/,
);

console.log(
  "Validated oversized Excel backup save, complete restore, Version 1 compatibility, and missing-part rejection.",
);
