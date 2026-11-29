/** Office.js calls: read the open workbook, write the add-in's own sheets, read review decisions. */
import { columnLetter, DECISION_VALUES, REVIEW_SHEET, type Table } from "./rows";

/** Worksheet-scoped name that marks a sheet as created by this add-in (saved with the workbook). */
export const OWNER_MARK = "CollectionsAgentOwner";
const SLICE = 4 * 1024 * 1024;
const MAX_BYTES = 25 * 1024 * 1024;
const CHUNK = 500;

export class SheetConflict extends Error {
  constructor(name: string) {
    super(`A sheet named '${name}' already exists and was not created by the Collections add-in. Rename it and try again.`);
  }
}

/** The whole workbook as .xlsx bytes (Office.context.document.getFileAsync, in slices). */
export function readWorkbook(): Promise<Blob> {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: SLICE }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(res.error?.message ?? "Could not read the workbook"));
      const file = res.value;
      if (file.size > MAX_BYTES) {
        file.closeAsync();
        return reject(new Error("The workbook is larger than 25 MB."));
      }
      const parts: Uint8Array[] = [];
      const next = (i: number): void => {
        if (i >= file.sliceCount) {
          file.closeAsync();
          resolve(new Blob(parts as BlobPart[], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
          return;
        }
        file.getSliceAsync(i, (s) => {
          if (s.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            reject(new Error(s.error?.message ?? `Could not read slice ${i}`));
            return;
          }
          parts.push(new Uint8Array(s.value.data as number[]));
          next(i + 1);
        });
      };
      next(0);
    });
  });
}

/** The add-in's own sheet called `name`: created and marked if missing, cleared if marked, refused otherwise. */
async function ownedSheet(ctx: Excel.RequestContext, name: string): Promise<Excel.Worksheet> {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
  await ctx.sync();
  if (ws.isNullObject) {
    const created = ctx.workbook.worksheets.add(name);
    const mark = created.names.add(OWNER_MARK, created.getRange("A1"), "Created by the Collections add-in; replaced on every run.");
    mark.visible = false;
    return created;
  }
  const mark = ws.names.getItemOrNullObject(OWNER_MARK);
  ws.protection.load("protected");
  await ctx.sync();
  if (mark.isNullObject) throw new SheetConflict(name);
  if (ws.protection.protected) ws.protection.unprotect();
  ws.getRange().clear();
  return ws;
}

export interface RenderOptions {
  /** 0-based column left unlocked with an APPROVE/HOLD drop-down; the rest of the sheet is protected. */
  editableColumn?: number;
}

export async function renderSheet(name: string, table: Table, opts: RenderOptions = {}): Promise<void> {
  await Excel.run(async (ctx) => {
    const ws = await ownedSheet(ctx, name);
    const width = table[0]?.length ?? 1;
    const last = columnLetter(width);
    for (let start = 0; start < table.length; start += CHUNK) {
      const part = table.slice(start, start + CHUNK);
      const range = ws.getRange(`A${start + 1}:${last}${start + part.length}`);
      // Text format first, so a value that looks like a formula is stored as literal text.
      range.numberFormat = part.map((r) => r.map((c) => (typeof c === "number" ? "General" : "@")));
      range.values = part;
    }
    const header = ws.getRange(`A1:${last}1`);
    header.format.font.bold = true;
    header.format.fill.color = "#DEECF9";
    ws.freezePanes.freezeRows(1);
    ws.getRange(`A1:${last}${Math.max(table.length, 1)}`).format.autofitColumns();
    if (opts.editableColumn !== undefined && table.length > 1) {
      const col = columnLetter(opts.editableColumn + 1);
      const editable = ws.getRange(`${col}2:${col}${table.length}`);
      editable.format.protection.locked = false;
      editable.format.fill.color = "#FFF4CE";
      editable.dataValidation.clear();
      editable.dataValidation.rule = { list: { inCellDropDown: true, source: DECISION_VALUES.join(",") } };
      ws.protection.protect({ allowFormatColumns: true, allowAutoFilter: true });
    }
    await ctx.sync();
  });
}

export async function readReviewValues(): Promise<unknown[][]> {
  return Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(REVIEW_SHEET);
    await ctx.sync();
    if (ws.isNullObject) throw new Error(`No '${REVIEW_SHEET}' sheet: run collections first.`);
    const used = ws.getUsedRange();
    used.load("values");
    await ctx.sync();
    return used.values as unknown[][];
  });
}

export async function activate(name: string): Promise<void> {
  await Excel.run(async (ctx) => {
    ctx.workbook.worksheets.getItem(name).activate();
    await ctx.sync();
  });
}
