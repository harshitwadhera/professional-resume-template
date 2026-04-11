import { Injectable } from "@angular/core";

import type {
  BuildResponse,
  MetaResponse,
  ResumeData,
  ResumeResponse,
  SaveResumeResponse,
  ScriptInfo,
  TemplatesResponse,
} from "../models/resume.model";

@Injectable({ providedIn: "root" })
export class ReviewApiService {
  async getTemplates(): Promise<TemplatesResponse> {
    return this.fetchJson<TemplatesResponse>("/api/templates");
  }

  async getScriptInfo(template: string): Promise<ScriptInfo> {
    return this.fetchJson<ScriptInfo>(`/api/script?template=${encodeURIComponent(template)}`);
  }

  async getResume(): Promise<ResumeResponse> {
    return this.fetchJson<ResumeResponse>("/api/resume");
  }

  async saveResume(resume: ResumeData): Promise<SaveResumeResponse> {
    return this.fetchJson<SaveResumeResponse>("/api/resume", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ resume }),
    });
  }

  async getMeta(template: string): Promise<MetaResponse> {
    return this.fetchJson<MetaResponse>(`/api/meta?template=${encodeURIComponent(template)}`);
  }

  async buildResume(template: string): Promise<BuildResponse> {
    return this.fetchJson<BuildResponse>("/api/build", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ template }),
    });
  }

  async getDocxBuffer(template: string): Promise<ArrayBuffer | null> {
    const response = await fetch(`/api/docx?template=${encodeURIComponent(template)}`);

    if (response.status === 404) {
      return null;
    }

    if (!response.ok) {
      throw new Error("Unable to load DOCX preview.");
    }

    return response.arrayBuffer();
  }

  private async fetchJson<T>(url: string, options: RequestInit = {}): Promise<T> {
    const response = await fetch(url, options);
    const payload = (await response.json().catch(() => ({}))) as { error?: string };

    if (!response.ok) {
      throw new Error(payload.error || "Request failed.");
    }

    return payload as T;
  }
}
