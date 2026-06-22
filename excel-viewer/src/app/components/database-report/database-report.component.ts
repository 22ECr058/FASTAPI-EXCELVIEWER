import { Component, inject } from '@angular/core';
import { ApiService } from '../../services/api.service';
import { FileManagerService } from '../../services/file-manager.service';

@Component({
  selector: 'app-upload',
  standalone: true,
  templateUrl: './database-report.component.html',
  styleUrl: './database-report.component.css'
})
export class UploadComponent {
  private api         = inject(ApiService);
  private fileManager = inject(FileManagerService);

  isViewing    = false;
  isDownloading = false;
  errorMessage = '';

  /** View: backend generates xlsx → returns fileUrl → UniverService fetches + renders */
  async onView(): Promise<void> {
    this.errorMessage = '';
    this.isViewing = true;
    try {
      const { fileUrl, fileName } = await this.api.getFileUrl();
      this.fileManager.setFile(fileUrl, fileName);
    } catch (err) {
      this.errorMessage = 'Failed to load report. Please try again.';
    } finally {
      this.isViewing = false;
    }
  }

  /** Download: backend generates xlsx → streams as attachment → browser saves */
  async onDownload(): Promise<void> {
    this.errorMessage = '';
    this.isDownloading = true;
    try {
      await this.api.downloadExcel();
    } catch (err) {
      this.errorMessage = 'Failed to download. Please try again.';
    } finally {
      this.isDownloading = false;
    }
  }
}