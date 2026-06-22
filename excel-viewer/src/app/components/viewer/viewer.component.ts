import {
  Component, Input, OnChanges, SimpleChanges,
  OnDestroy, ViewChild, ElementRef, AfterViewInit,
  Output, EventEmitter,
} from '@angular/core';
import { CommonModule } from '@angular/common';
import { UniverService } from '../../services/univer.service';

@Component({
  selector: 'app-viewer',
  standalone: true,
  imports: [CommonModule],
  templateUrl: './viewer.component.html',
  styleUrls: ['./viewer.component.css'],
})
export class ViewerComponent implements AfterViewInit, OnChanges, OnDestroy {

  @ViewChild('univerContainer', { static: true })
  containerRef!: ElementRef<HTMLDivElement>;

  @Input() fileUrl: string | null = null;   // URL from backend static mount
  @Input() fileName: string = '';
  @Input() isLoading = false;

  @Output() back = new EventEmitter<void>();
  @Output() download = new EventEmitter<void>();

  mountError: string | null = null;

  constructor(private univerService: UniverService) {}

  ngAfterViewInit(): void {
    if (this.fileUrl) this.mountUniver();
  }

  ngOnChanges(changes: SimpleChanges): void {
    if (changes['fileUrl'] && this.containerRef) {
      if (this.fileUrl) this.mountUniver();
      else this.univerService.destroy();
    }
  }

  ngOnDestroy(): void {
    this.univerService.destroy();
  }

  onBack(): void {
    this.univerService.destroy();
    this.back.emit();
  }

  onDownload(): void {
    this.download.emit();
  }

  private async mountUniver(): Promise<void> {
    if (!this.fileUrl || !this.containerRef?.nativeElement) return;
    this.mountError = null;
    await new Promise(resolve => setTimeout(resolve, 300));
    if (!this.fileUrl) return;
    try {
      // UniverService fetches the xlsx from the URL, parses, and renders
      await this.univerService.mountFromUrl(this.containerRef.nativeElement, this.fileUrl);
    } catch (err) {
      this.mountError = err instanceof Error ? err.message : 'Failed to load spreadsheet.';
    }
  }
}