import { Component, inject, computed } from '@angular/core';
import { FileManagerService } from './services/file-manager.service';
import { ApiService } from './services/api.service';
import { UploadComponent } from './components/database-report/database-report.component';
import { ViewerComponent } from './components/viewer/viewer.component';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [UploadComponent, ViewerComponent],
  templateUrl: './app.component.html',
  styleUrl: './app.component.css'
})
export class AppComponent {
  fileManager = inject(FileManagerService);
  api         = inject(ApiService);
  hasFile     = computed(() => this.fileManager.fileUrl() !== null);

  onBack(): void {
    this.fileManager.clearFile();
  }

  onDownload(): void {
    this.api.downloadExcel();
  }
}