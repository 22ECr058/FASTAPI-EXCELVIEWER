import { Injectable } from '@angular/core';
import * as ExcelJS from 'exceljs';

export interface CellData {
  v: string | number | boolean | null;
  s?: CellStyle;
  t?: string;
}

export interface CellStyle {
  bl?: number; it?: number; ht?: number; vt?: number;
  bg?: string; cl?: { rgb: string }; fs?: number; bd?: BorderStyle;
}

export interface BorderStyle {
  t?: { s: number; cl: { rgb: string } };
  b?: { s: number; cl: { rgb: string } };
  l?: { s: number; cl: { rgb: string } };
  r?: { s: number; cl: { rgb: string } };
}

export interface MergeInfo {
  startRow: number; startColumn: number;
  endRow: number; endColumn: number;
}

export interface ParsedSheet {
  name: string;
  cellData: { [row: number]: { [col: number]: CellData } };
  rowCount: number;
  columnCount: number;
  columnWidths: { [col: number]: number };
  rowHeights: { [row: number]: number };
  merges: MergeInfo[];
}

export interface ParsedWorkbook {
  sheets: ParsedSheet[];
  activeSheet: number;
}

@Injectable({ providedIn: 'root' })
export class ExcelParserService {
  private readonly emptyRowBuffer = 1000;

  async parseFile(file: File): Promise<ParsedWorkbook> {
    const arrayBuffer = await file.arrayBuffer();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(arrayBuffer);
    if (workbook.worksheets.length === 0) throw new Error('No worksheets found.');
    return {
      sheets: workbook.worksheets.map(ws => this.parseWorksheet(ws)),
      activeSheet: 0,
    };
  }

  private parseWorksheet(ws: ExcelJS.Worksheet): ParsedSheet {
    const cellData: { [row: number]: { [col: number]: CellData } } = {};
    const columnWidths: { [col: number]: number } = {};
    const rowHeights: { [row: number]: number } = {};
    const merges: MergeInfo[] = [];
    let maxRow = 0, maxCol = 0;

    ws.columns?.forEach((col, idx) => {
      if (col.width && col.width > 0)
        columnWidths[idx] = Math.min(Math.round(col.width * 9), 200);
    });

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      const rowIdx = rowNumber - 1;
      if (row.height) rowHeights[rowIdx] = Math.min(Math.round(row.height * 1.33), 100);
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const colIdx = colNumber - 1;
        maxRow = Math.max(maxRow, rowIdx);
        maxCol = Math.max(maxCol, colIdx);
        const parsed = this.parseCell(cell);
        if (!parsed) return;
        if (!cellData[rowIdx]) cellData[rowIdx] = {};
        cellData[rowIdx][colIdx] = parsed;
      });
    });

    const raw = (ws as any)['_merges'] as Record<string, ExcelJS.Range> | undefined;
    if (raw) {
      for (const range of Object.values(raw)) {
        if (!range) continue;
        merges.push({
          startRow: range.top - 1, startColumn: range.left - 1,
          endRow: range.bottom - 1, endColumn: range.right - 1
        });
      }
    }

    const columnCount = Math.max(maxCol + 1, 1000);
    for (let col = 0; col < columnCount; col++) {
      let maxLength = 10;
      for (const row of Object.values(cellData)) {
        const cell = row[col];
        if (cell?.v != null) maxLength = Math.max(maxLength, String(cell.v).length);
      }
      columnWidths[col] = Math.max(columnWidths[col] ?? 0, Math.min(maxLength, 60) * 7 + 8);
    }

    return {
      name: ws.name,
      cellData,
      rowCount: Math.max(maxRow + 1 + this.emptyRowBuffer, this.emptyRowBuffer),
      columnCount,
      columnWidths,
      rowHeights,
      merges,
    };
  }

  private parseCell(cell: ExcelJS.Cell): CellData | null {
    let value: string | number | boolean | null = null;
    let type: 'n' | 's' | 'b' = 's';

    switch (cell.type) {
      case ExcelJS.ValueType.Number:
        value = parseFloat((cell.value as number).toPrecision(4)); type = 'n'; break;
      case ExcelJS.ValueType.String:
      case ExcelJS.ValueType.SharedString:
        value = cell.value as string; type = 's'; break;
      case ExcelJS.ValueType.Boolean:
        value = cell.value as boolean; type = 'b'; break;
      case ExcelJS.ValueType.Formula: {
        const r = (cell.value as ExcelJS.CellFormulaValue).result;
        if (r == null) return null;
        if (typeof r === 'number') { value = parseFloat(r.toPrecision(4)); type = 'n'; }
        else if (typeof r === 'boolean') { value = r; type = 'b'; }
        else { value = String(r); type = 's'; }
        break;
      }
      case ExcelJS.ValueType.Date: {
        const d = cell.value as Date;
        const numFmt = cell.numFmt ?? '';

        if (this.isDurationFormat(numFmt)) {
          // Duration — e.g. [h]:mm:ss → 00:30:00
          const totalSeconds = Math.round(
            d.getUTCHours() * 3600 + d.getUTCMinutes() * 60 + d.getUTCSeconds()
          );
          const h = Math.floor(totalSeconds / 3600);
          const m = Math.floor((totalSeconds % 3600) / 60);
          const s = totalSeconds % 60;
          value = `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
        } else if (this.isDateTimeFormat(numFmt)) {
          // DateTime — e.g. yyyy-mm-dd hh:mm:ss → 2026-06-01 09:30:00
          const date = `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
          const time = `${String(d.getUTCHours()).padStart(2, '0')}:${String(d.getUTCMinutes()).padStart(2, '0')}:${String(d.getUTCSeconds()).padStart(2, '0')}`;
          value = `${date} ${time}`;
        } else if (this.isTimeOnlyFormat(numFmt)) {
          // Time only — e.g. hh:mm:ss → 09:30:00
          value = `${String(d.getUTCHours()).padStart(2, '0')}:${String(d.getUTCMinutes()).padStart(2, '0')}:${String(d.getUTCSeconds()).padStart(2, '0')}`;
        } else {
          // Date only — e.g. 2026-06-01
          value = `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
        }
        type = 's'; break;
      }
      case ExcelJS.ValueType.RichText:
        value = (cell.value as ExcelJS.CellRichTextValue).richText?.map(p => p.text).join('') ?? '';
        type = 's'; break;
      case ExcelJS.ValueType.Error:
        value = '#ERROR'; type = 's'; break;
      default: return null;
    }

    if (value === null) return null;
    const style = this.parseStyle(cell);
    const cellData: CellData = { v: value, t: type };
    if (Object.keys(style).length > 0) cellData.s = style;
    return cellData;
  }

  /**
   * Returns true if the format is a time-of-day format (e.g. hh:mm:ss, h:mm AM/PM).
   * These do NOT have elapsed-hour brackets like [h].
   */
  private isTimeOnlyFormat(numFmt: string): boolean {
    if (!numFmt) return false;
    const fmt = numFmt.toLowerCase();
    const hasBracketedHour = /\[h\]/.test(fmt);
    if (hasBracketedHour) return false; // that's a duration format
    const hasTimePart = /h.*:.*m|m.*:.*s/.test(fmt);
    const hasDatePart = /[dy]|(?<![a-z])m(?!m*:)/.test(fmt); // y or d = date; m not followed by : = month
    return hasTimePart && !hasDatePart;
  }

  /**
   * Returns true if the format contains both date AND time tokens.
   * e.g. "yyyy-mm-dd hh:mm:ss" or "dd/mm/yyyy h:mm"
   */
  private isDateTimeFormat(numFmt: string): boolean {
    if (!numFmt) return false;
    const fmt = numFmt.toLowerCase();
    const hasDatePart = /[dy]/.test(fmt);
    const hasTimePart = /h.*:.*m|m.*:.*s/.test(fmt);
    return hasDatePart && hasTimePart;
  }

  /**
   * Returns true if the format uses elapsed/duration notation like [h]:mm:ss or [mm]:ss.
   * Excel uses this for durations > 24h or for explicit duration columns.
   */
  private isDurationFormat(numFmt: string): boolean {
    if (!numFmt) return false;
    return /\[h\]|\[m\]|\[s\]/.test(numFmt.toLowerCase());
  }

  private parseStyle(cell: ExcelJS.Cell): CellStyle {
    const style: CellStyle = {};
    const font = cell.font ?? {};
    const alignment = cell.alignment ?? {};
    const fill = cell.fill as ExcelJS.FillPattern | undefined;
    const border = cell.border ?? {};

    if (font.bold) style.bl = 1;
    if (font.italic) style.it = 1;
    if (font.size) style.fs = font.size;
    if (font.color?.argb) style.cl = { rgb: font.color.argb };
    if (alignment.horizontal)
      style.ht = ({ left: 1, center: 2, right: 3 } as any)[alignment.horizontal] ?? 1;
    if (alignment.vertical)
      style.vt = ({ top: 1, middle: 2, bottom: 3 } as any)[alignment.vertical] ?? 2;
    if (fill?.type === 'pattern' && fill.fgColor?.argb && fill.fgColor.argb !== 'FF000000')
      style.bg = fill.fgColor.argb;

    const bd: BorderStyle = {};
    if (border.top?.color?.argb)    bd.t = { s: 1, cl: { rgb: border.top.color.argb } };
    if (border.bottom?.color?.argb) bd.b = { s: 1, cl: { rgb: border.bottom.color.argb } };
    if (border.left?.color?.argb)   bd.l = { s: 1, cl: { rgb: border.left.color.argb } };
    if (border.right?.color?.argb)  bd.r = { s: 1, cl: { rgb: border.right.color.argb } };
    if (Object.keys(bd).length > 0) style.bd = bd;

    return style;
  }
}