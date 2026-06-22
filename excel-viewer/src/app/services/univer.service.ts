import { Injectable } from '@angular/core';
import { Univer, LocaleType, UniverInstanceType, ICommandService } from '@univerjs/core';
import { UniverRenderEnginePlugin } from '@univerjs/engine-render';
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula';
import { UniverUIPlugin } from '@univerjs/ui';
import { UniverDocsPlugin } from '@univerjs/docs';
import { UniverDocsUIPlugin } from '@univerjs/docs-ui';
import { UniverSheetsPlugin } from '@univerjs/sheets';
import { UniverSheetsUIPlugin } from '@univerjs/sheets-ui';
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula';
import { ExcelParserService, ParsedWorkbook, ParsedSheet } from './excel-parser.service';

import SheetsEnUS from '@univerjs/sheets/locale/en-US';
import SheetsUIEnUS from '@univerjs/sheets-ui/locale/en-US';
import UIEnUS from '@univerjs/ui/locale/en-US';

const BLOCKED_COMMANDS = [
  'sheet.command.set-range-values',
  'sheet.command.clear-selection-content',
  'sheet.command.clear-selection-all',
  'sheet.command.insert-row', 'sheet.command.remove-row',
  'sheet.command.insert-col', 'sheet.command.remove-col',
  'sheet.command.set-style', 'sheet.command.paste',
  'sheet.command.cut', 'sheet.command.move-range',
  'sheet.command.set-frozen', 'sheet.command.merge-cell',
  'sheet.command.add-worksheet', 'sheet.command.remove-worksheet',
  'sheet.command.rename-worksheet',
  'sheet.command.delete-worksheet',
  'sheet.command.copy-worksheet',
  'sheet.command.change-worksheet-color',
  'sheet.command.hide-worksheet',
  'sheet.command.unhide-worksheet',
  'sheet.command.protect-worksheet',
  'sheet.command.unprotect-worksheet',
  'doc.command.insert-text', 'doc.command.delete-text',
];

@Injectable({ providedIn: 'root' })
export class UniverService {
  private univer?: Univer;
  private commandDisposable?: { dispose: () => void };
  private menuObserver?: MutationObserver;

  constructor(private parser: ExcelParserService) {}

  async mountFromUrl(container: HTMLElement, fileUrl: string): Promise<void> {
    this.destroy();

    // 1. Fetch xlsx bytes
    const response = await fetch(fileUrl);
    if (!response.ok) {
      throw new Error(`Failed to fetch file: ${response.status} ${response.statusText}`);
    }
    const arrayBuffer = await response.arrayBuffer();

    // 2. Parse with ExcelParserService — handles styles, alignment, merges
    const file = new File([arrayBuffer], 'report.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const parsedWorkbook = await this.parser.parseFile(file);

    // 3. Convert to Univer workbook data
    const workbookData = this.buildWorkbookData(parsedWorkbook);

    // 4. Boot Univer
    this.bootUniver(container, workbookData);
  }

  private buildWorkbookData(wb: ParsedWorkbook): any {
    const sheets: Record<string, any> = {};
    const sheetOrder: string[] = [];

    wb.sheets.forEach((sheet: ParsedSheet, index: number) => {
      const id = `sheet-${index + 1}`;
      sheetOrder.push(id);

      const columnData: Record<number, { w: number }> = {};
      for (const [col, width] of Object.entries(sheet.columnWidths)) {
        columnData[Number(col)] = { w: Number(width) };
      }

      const rowData: Record<number, { h: number }> = {};
      for (const [row, height] of Object.entries(sheet.rowHeights)) {
        rowData[Number(row)] = { h: Number(height) };
      }

      sheets[id] = {
        id,
        name: sheet.name,
        cellData: sheet.cellData,
        rowCount: sheet.rowCount,
        columnCount: sheet.columnCount,
        columnData,
        rowData,
        mergeData: sheet.merges.map(m => ({
          startRow: m.startRow, startColumn: m.startColumn,
          endRow: m.endRow, endColumn: m.endColumn,
        })),
        showGridlines: 1,
      };
    });

    return {
      id: 'workbook-1',
      name: 'Workbook',
      appVersion: '0.24.0',
      sheets,
      sheetOrder,
    };
  }

  private bootUniver(container: HTMLElement, workbookData: any): void {
    this.univer = new Univer({
      locale: LocaleType.EN_US,
      locales: {
        [LocaleType.EN_US]: { ...SheetsEnUS, ...SheetsUIEnUS, ...UIEnUS },
      },
    });

    this.univer.registerPlugin(UniverRenderEnginePlugin);
    this.univer.registerPlugin(UniverFormulaEnginePlugin);
    this.univer.registerPlugin(UniverUIPlugin, { container, header: false, footer: true });
    this.univer.registerPlugin(UniverDocsPlugin);
    this.univer.registerPlugin(UniverDocsUIPlugin);
    this.univer.registerPlugin(UniverSheetsPlugin);
    this.univer.registerPlugin(UniverSheetsUIPlugin);
    this.univer.registerPlugin(UniverSheetsFormulaPlugin);

    this.univer.createUnit(UniverInstanceType.UNIVER_SHEET, workbookData);

    this.startMenuObserver();

    try {
      const injector = (this.univer as any).__getInjector();
      const commandService: ICommandService = injector.get(ICommandService);
      this.commandDisposable = commandService.beforeCommandExecuted((command) => {
        if (BLOCKED_COMMANDS.includes(command.id)) {
          throw new Error('Blocked: sheet is read-only.');
        }
      });
    } catch (e) {
      console.warn('Read-only interceptor failed:', e);
    }
  }

  private startMenuObserver(): void {
    this.menuObserver = new MutationObserver(() => {
      document.querySelectorAll('section[class*="univer-popup"]').forEach(el => {
        const htmlEl = el as HTMLElement;
        const text = htmlEl.innerText || '';
        if (text.includes('Delete') || text.includes('Copy') ||
            text.includes('Rename') || text.includes('Hide') ||
            text.includes('Protect')) {
          htmlEl.style.display = 'none';
          document.body.style.removeProperty('pointer-events');
          document.body.removeAttribute('data-scroll-locked');
        }
      });
      document.querySelectorAll('[class*="univer-sidebar"]').forEach(el => {
        (el as HTMLElement).style.display = 'none';
      });
    });
    this.menuObserver.observe(document.body, { childList: true, subtree: true });
  }

  private stopMenuObserver(): void {
    this.menuObserver?.disconnect();
    this.menuObserver = undefined;
  }

  destroy(): void {
    this.stopMenuObserver();
    try { this.commandDisposable?.dispose(); } catch (_) {}
    try { this.univer?.dispose(); } catch (_) {}
    this.univer = undefined;
    this.commandDisposable = undefined;
  }
}