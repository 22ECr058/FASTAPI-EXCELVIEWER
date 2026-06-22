import { Component, inject, computed } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FileManagerService } from '../../services/file-manager.service';

@Component({
  selector: 'app-tabs',
  standalone: true,
  imports: [CommonModule],
  templateUrl: './tabs.component.html',
  styleUrl: './tabs.component.css'
})
export class TabsComponent {
  fileManager = inject(FileManagerService);
  sheets = computed(() => this.fileManager.workbook()?.sheets ?? []);
}