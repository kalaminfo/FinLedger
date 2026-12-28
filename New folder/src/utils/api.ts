export class ApiClient {
  private token: string | null = null;
  private baseUrl: string = (import.meta.env.VITE_API_BASE_URL || '').replace(/\/+$/, '');

  setToken(token: string | null) {
    this.token = token;
  }

  getToken(): string | null {
    return this.token;
  }

  setBaseUrl(url: string) {
    const clean = String(url || '').trim().replace(/\/+$/, '');
    if (!clean) {
      this.baseUrl = '';
      return;
    }
    if (!/^https?:\/\//i.test(clean)) {
      throw new Error('Server URL must start with http:// or https://');
    }
    this.baseUrl = clean;
  }

  getBaseUrl(): string {
    return this.baseUrl;
  }

  resolveUrl(url: string): string {
    if (/^https?:\/\//i.test(url)) return url;
    return this.baseUrl ? `${this.baseUrl}${url}` : url;
  }

  async request<T>(url: string, options: RequestInit = {}): Promise<T> {
    const headers = new Headers(options.headers || {});
    if (this.token) {
      headers.set('Authorization', `Bearer ${this.token}`);
    }
    if (options.body && !headers.has('Content-Type')) {
      headers.set('Content-Type', 'application/json');
    }

    const res = await fetch(this.resolveUrl(url), { ...options, headers });
    if (!res.ok) {
      let message = `Request failed (${res.status})`;
      try {
        const payload = (await res.json()) as { error?: string };
        if (payload.error) message = payload.error;
      } catch {
        // ignore JSON parse error
      }
      throw new Error(message);
    }
    return (await res.json()) as T;
  }

  async fetchPdfBlobUrl(pdfId: string): Promise<string> {
    const headers = new Headers();
    if (this.token) {
      headers.set('Authorization', `Bearer ${this.token}`);
    }
    const res = await fetch(this.resolveUrl(`/api/pdfs/${encodeURIComponent(pdfId)}`), { headers });
    if (!res.ok) {
      throw new Error('Unable to load PDF document.');
    }
    const blob = await res.blob();
    return URL.createObjectURL(blob);
  }
}

export const api = new ApiClient();
