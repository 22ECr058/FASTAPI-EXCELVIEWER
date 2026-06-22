import { Injectable, signal, computed } from '@angular/core';

@Injectable({ providedIn: 'root' })
export class FileManagerService {
  private _fileUrl  = signal<string | null>(null);
  private _fileName = signal<string>('report.xlsx');

  fileUrl  = computed(() => this._fileUrl());
  fileName = computed(() => this._fileName());

  setFile(url: string, fileName: string): void {
    this._fileUrl.set(url);
    this._fileName.set(fileName);
  }

  clearFile(): void {
    this._fileUrl.set(null);
    this._fileName.set('report.xlsx');
  }
}