export const BACKUP_PAYLOAD_CELL_LIMIT = 30_000;

export type BackupWorkbookRow = {
  "Record Type": string;
  "Record ID": string;
  "Payload Part": number;
  "Payload Parts": number;
  Payload: string;
};

export type BackupRecord = {
  type: string;
  id: string;
  payload: string;
};

function splitBackupPayload(payload: string) {
  const parts: string[] = [];
  let offset = 0;
  while (offset < payload.length) {
    let end = Math.min(offset + BACKUP_PAYLOAD_CELL_LIMIT, payload.length);
    const lastCode = payload.charCodeAt(end - 1);
    const nextCode = payload.charCodeAt(end);
    if (
      end < payload.length &&
      lastCode >= 0xd800 &&
      lastCode <= 0xdbff &&
      nextCode >= 0xdc00 &&
      nextCode <= 0xdfff
    ) {
      end -= 1;
    }
    parts.push(payload.slice(offset, end));
    offset = end;
  }
  return parts.length ? parts : [""];
}

export function backupWorkbookRows(
  type: string,
  id: string,
  value: unknown,
): BackupWorkbookRow[] {
  const serialized = JSON.stringify(value);
  if (serialized === undefined) {
    throw new Error("Backup records must contain a JSON value");
  }
  const parts = splitBackupPayload(serialized);
  return parts.map((payload, index) => ({
    "Record Type": type,
    "Record ID": id,
    "Payload Part": index + 1,
    "Payload Parts": parts.length,
    Payload: payload,
  }));
}

export function assembleBackupRecords(
  rows: Record<string, unknown>[],
): BackupRecord[] {
  const records = new Map<
    string,
    {
      type: string;
      id: string;
      totalParts: number;
      parts: Map<number, string>;
    }
  >();
  for (const row of rows) {
    const type = String(row["Record Type"] ?? "");
    const id = String(row["Record ID"] ?? "");
    const part = Number(row["Payload Part"] || 1);
    const totalParts = Number(row["Payload Parts"] || 1);
    if (
      !type ||
      !Number.isSafeInteger(part) ||
      !Number.isSafeInteger(totalParts) ||
      part < 1 ||
      totalParts < 1 ||
      part > totalParts
    ) {
      throw new Error("Invalid backup record part");
    }
    const key = JSON.stringify([type, id]);
    const record = records.get(key) ?? {
      type,
      id,
      totalParts,
      parts: new Map<number, string>(),
    };
    if (record.totalParts !== totalParts || record.parts.has(part)) {
      throw new Error("Duplicate or inconsistent backup record part");
    }
    record.parts.set(part, String(row.Payload ?? ""));
    records.set(key, record);
  }
  return [...records.values()].map((record) => {
    if (record.parts.size !== record.totalParts) {
      throw new Error("Incomplete backup record");
    }
    const payload = Array.from(
      { length: record.totalParts },
      (_, index) => record.parts.get(index + 1),
    );
    if (payload.some((part) => part === undefined)) {
      throw new Error("Missing backup record part");
    }
    return {
      type: record.type,
      id: record.id,
      payload: payload.join(""),
    };
  });
}
