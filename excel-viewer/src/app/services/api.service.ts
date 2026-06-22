import { Injectable, inject } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { firstValueFrom } from 'rxjs';
import { environment } from '../../environments/environment';

@Injectable({ providedIn: 'root' })
export class ApiService {
  private http    = inject(HttpClient);
  private baseUrl = environment.apiUrl;  // http://localhost:8000

  /**
   * View button:
   * Tells backend to generate the .xlsx, returns the static file URL.
   * The URL is passed to UniverService which fetches + renders it directly.
   */
  async getFileUrl(): Promise<{ fileUrl: string; fileName: string }> {
    return await firstValueFrom(
      this.http.get<{ fileUrl: string; fileName: string }>(
        `${this.baseUrl}/api/export/generate`
      )
    );
  }

  /**
   * Download button:
   * Backend generates .xlsx and streams it as a file attachment.
   */
  async downloadExcel(): Promise<void> {
    const blob = await firstValueFrom(
      this.http.get(`${this.baseUrl}/api/export/download`, { responseType: 'blob' })
    );
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `report_${new Date().toISOString().split('T')[0]}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}