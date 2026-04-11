import { CommonModule } from "@angular/common";
import {
  ChangeDetectorRef,
  Component,
  ElementRef,
  OnInit,
  ViewChild,
  inject,
} from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./app.component.html";
import styles from "./app.component.css";
import { AwardsSectionComponent } from "./components/awards-section/awards-section.component";
import { BasicsSectionComponent } from "./components/basics-section/basics-section.component";
import { ContactSectionComponent } from "./components/contact-section/contact-section.component";
import { EducationSectionComponent } from "./components/education-section/education-section.component";
import { ExperienceSectionComponent } from "./components/experience-section/experience-section.component";
import { HighlightsSectionComponent } from "./components/highlights-section/highlights-section.component";
import { ProjectsSectionComponent } from "./components/projects-section/projects-section.component";
import { SkillsSectionComponent } from "./components/skills-section/skills-section.component";
import type {
  AwardItem,
  ContactItem,
  EducationEditorItem,
  EducationItem,
  ExperienceEditorItem,
  MetaResponse,
  ProjectEditorItem,
  ResumeData,
  ResumeEditorState,
  SkillCategory,
  SkillRowEditorItem,
  TemplateInfo,
} from "./models/resume.model";
import { ReviewApiService } from "./services/review-api.service";

declare const docx: {
  renderAsync(
    data: ArrayBuffer,
    container: HTMLElement,
    styleContainer: HTMLElement | null,
    options: Record<string, unknown>,
  ): Promise<void>;
};

type StatusTone = "neutral" | "success" | "warning" | "error";

@Component({
  selector: "app-root",
  standalone: true,
  imports: [
    CommonModule,
    FormsModule,
    AwardsSectionComponent,
    BasicsSectionComponent,
    ContactSectionComponent,
    EducationSectionComponent,
    ExperienceSectionComponent,
    HighlightsSectionComponent,
    ProjectsSectionComponent,
    SkillsSectionComponent,
  ],
  template,
  styles: [styles],
})
export class AppComponent implements OnInit {
  @ViewChild("previewViewer", { static: true })
  previewViewer!: ElementRef<HTMLDivElement>;

  private readonly api = inject(ReviewApiService);
  private readonly cdr = inject(ChangeDetectorRef);

  resumePath = "Loading resume data...";
  scriptPath = "";
  outputMetaText = "Loading output...";
  downloadLabel = "Download Resume";
  saveStatusText = "Loading editor...";
  saveTone: StatusTone = "neutral";
  selectedTemplate = "professional-template";
  templates: TemplateInfo[] = [];

  isDirty = false;
  isSaving = false;
  isBuilding = false;
  isRefreshing = false;

  editor: ResumeEditorState = this.createEmptyEditor();

  async ngOnInit(): Promise<void> {
    await this.loadTemplates();
    await this.refreshAll(true);
  }

  get downloadHref(): string {
    return `/download/docx?template=${encodeURIComponent(this.selectedTemplate)}`;
  }

  markDirty(): void {
    this.isDirty = true;
    this.setStatus("You have unsaved edits.", "warning");
  }

  addContact(): void {
    this.editor.contact.push({ tag: "", value: "" });
    this.markDirty();
  }

  removeContact(index: number): void {
    this.editor.contact.splice(index, 1);
    this.markDirty();
  }

  addExperience(): void {
    this.editor.experience.push(this.createExperienceEditorItem());
    this.markDirty();
  }

  removeExperience(index: number): void {
    this.editor.experience.splice(index, 1);
    this.markDirty();
  }

  addEducation(): void {
    this.editor.educationEntries.push(this.createEducationEditorItem());
    this.markDirty();
  }

  removeEducation(index: number): void {
    this.editor.educationEntries.splice(index, 1);
    this.markDirty();
  }

  addSkillRow(): void {
    this.editor.skillRows.push({ skillsText: "" });
    this.markDirty();
  }

  removeSkillRow(index: number): void {
    this.editor.skillRows.splice(index, 1);
    this.markDirty();
  }

  addSkillCategory(): void {
    this.editor.skillCategories.push({ label: "", value: "" });
    this.markDirty();
  }

  removeSkillCategory(index: number): void {
    this.editor.skillCategories.splice(index, 1);
    this.markDirty();
  }

  addProject(): void {
    this.editor.projects.push(this.createProjectEditorItem());
    this.markDirty();
  }

  removeProject(index: number): void {
    this.editor.projects.splice(index, 1);
    this.markDirty();
  }

  addAward(): void {
    this.editor.certificationsAwards.push({ title: "", details: "" });
    this.markDirty();
  }

  removeAward(index: number): void {
    this.editor.certificationsAwards.splice(index, 1);
    this.markDirty();
  }

  async saveDetails(): Promise<void> {
    if (this.isSaving || this.isBuilding) {
      return;
    }

    this.isSaving = true;

    try {
      await this.persistResume("Saving details...");
    } finally {
      this.isSaving = false;
      this.cdr.detectChanges();
    }
  }

  async buildResume(): Promise<void> {
    if (this.isBuilding) {
      return;
    }

    this.isBuilding = true;
    this.isSaving = true;

    try {
      await this.persistResume("Saving details and building DOCX...");
      const response = await this.api.buildResume(this.selectedTemplate);
      await Promise.all([this.loadMeta(), this.loadPreview()]);
      this.setStatus(response.build.stdout || "Resume built successfully.", "success");
    } catch (error) {
      this.setStatus(this.getErrorMessage(error), "error");
    } finally {
      this.isBuilding = false;
      this.isSaving = false;
      this.cdr.detectChanges();
    }
  }

  async reloadSaved(): Promise<void> {
    if (this.isDirty) {
      const shouldContinue = window.confirm(
        "Reload saved data and discard the unsaved edits on this page?",
      );

      if (!shouldContinue) {
        return;
      }
    }

    await this.refreshAll(true);
  }

  async onTemplateChange(): Promise<void> {
    await this.refreshAll(false);
  }

  private async refreshAll(reloadForm: boolean): Promise<void> {
    this.isRefreshing = true;

    try {
      await Promise.all([
        this.loadScriptInfo(),
        this.loadMeta(),
        ...(reloadForm ? [this.loadResume()] : []),
      ]);
      await this.loadPreview();
    } catch (error) {
      this.showPreviewMessage(this.getErrorMessage(error));
      this.setStatus(this.getErrorMessage(error), "error");
    } finally {
      this.isRefreshing = false;
      this.syncView();
    }
  }

  private async loadTemplates(): Promise<void> {
    const response = await this.api.getTemplates();
    this.templates = response.templates;

    if (!this.templates.some((template) => template.key === this.selectedTemplate) && this.templates.length) {
      this.selectedTemplate = this.templates[0].key;
    }
  }

  private async loadScriptInfo(): Promise<void> {
    const scriptInfo = await this.api.getScriptInfo(this.selectedTemplate);
    this.scriptPath = scriptInfo.path;
  }

  private async loadResume(): Promise<void> {
    const response = await this.api.getResume();
    this.resumePath = response.path;
    this.editor = this.toEditorState(response.resume);
    this.isDirty = false;
    this.setStatus("All changes are saved.", "success");
  }

  private async loadMeta(): Promise<void> {
    const meta = await this.api.getMeta(this.selectedTemplate);
    this.applyMeta(meta);
  }

  private async loadPreview(): Promise<void> {
    this.showPreviewMessage("Rendering DOCX preview...");
    this.syncView();
    const buffer = await this.api.getDocxBuffer(this.selectedTemplate);

    if (!buffer) {
      this.showPreviewMessage("DOCX output not found yet.");
      this.syncView();
      return;
    }

    const container = this.previewViewer.nativeElement;
    container.innerHTML = "";
    await docx.renderAsync(buffer, container, null, {
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
    });
    this.syncView();
  }

  private async persistResume(statusMessage: string): Promise<void> {
    try {
      this.setStatus(statusMessage, "neutral");
      const payload = this.toResumePayload();
      const requestStart = performance.now();
      const response = await this.api.saveResume(payload);
      const roundTripMs = performance.now() - requestStart;
      this.resumePath = response.path;
      this.isDirty = false;
      this.setStatus(
        `All changes are saved. Server write ${response.timing.writeMs.toFixed(1)} ms, roundtrip ${roundTripMs.toFixed(1)} ms.`,
        "success",
      );
      this.cdr.detectChanges();
    } catch (error) {
      this.setStatus(this.getErrorMessage(error), "error");
      this.cdr.detectChanges();
      throw error;
    }
  }

  private applyMeta(meta: MetaResponse): void {
    if (!meta.outputExists) {
      this.outputMetaText = `${meta.outputPath} is missing. Save details and build a fresh DOCX.`;
      this.downloadLabel = "Download Resume";
      return;
    }

    this.outputMetaText =
      `${meta.outputPath} | ${meta.outputSize ?? 0} bytes | updated ${this.formatDate(meta.outputModifiedAt)}`;
    this.downloadLabel = `Download ${meta.outputFileName}`;
  }

  private setStatus(message: string, tone: StatusTone): void {
    this.saveStatusText = message;
    this.saveTone = tone;
  }

  private syncView(): void {
    this.cdr.detectChanges();
  }

  private showPreviewMessage(message: string): void {
    const container = this.previewViewer.nativeElement;
    container.innerHTML = "";

    const paragraph = document.createElement("p");
    paragraph.className = "placeholder";
    paragraph.textContent = message;
    container.appendChild(paragraph);
  }

  private toEditorState(resume: ResumeData): ResumeEditorState {
    return {
      name: resume.name || "",
      role: resume.role || "",
      summary: resume.summary || "",
      contact: (resume.contact || []).map((item) => ({
        tag: item.tag || "",
        value: item.value || "",
      })),
      experience: (resume.experience || []).map((item) => ({
        title: item.title || "",
        company: item.company || "",
        dates: item.dates || "",
        location: item.location || "",
        bulletsText: (item.bullets || []).join("\n"),
      })),
      skillRows: (resume.skillRows || []).map((row) => ({
        skillsText: row.join(", "),
      })),
      skillCategories: (resume.skillCategories || []).map((item) => ({
        label: item.label || "",
        value: item.value || "",
      })),
      projects: (resume.projects || []).map((item) => ({
        title: item.title || "",
        dates: item.dates || "",
        bulletsText: (item.bullets || []).join("\n"),
      })),
      aiInnovationText: (resume.aiInnovation || []).join("\n"),
      volunteerExperienceText: (resume.volunteerExperience || []).join("\n"),
      interestsText: (resume.interests || []).join("\n"),
      certificationsAwards: (resume.certificationsAwards || []).map((item) => ({
        title: item.title || "",
        details: item.details || "",
      })),
      educationEntries: this.normalizeEducation(resume.education),
    };
  }

  private toResumePayload(): ResumeData {
    const educationEntries = this.editor.educationEntries
      .map((entry) => ({
        degree: entry.degree.trim(),
        institution: entry.institution.trim(),
        dates: entry.dates.trim(),
        location: entry.location.trim(),
      }))
      .filter((entry) => Object.values(entry).some(Boolean));

    const educationPayload: EducationItem | EducationItem[] =
      educationEntries.length === 0
        ? []
        : educationEntries.length === 1
          ? educationEntries[0]
          : educationEntries;

    return {
      name: this.editor.name.trim(),
      role: this.editor.role.trim(),
      summary: this.editor.summary.trim(),
      contact: this.editor.contact
        .map((item) => ({
          tag: item.tag.trim(),
          value: item.value.trim(),
        }))
        .filter((item) => item.tag || item.value),
      experience: this.editor.experience
        .map((item) => ({
          title: item.title.trim(),
          company: item.company.trim(),
          dates: item.dates.trim(),
          location: item.location.trim(),
          bullets: this.parseLines(item.bulletsText),
        }))
        .filter((item) =>
          [item.title, item.company, item.dates, item.location, ...item.bullets].some(Boolean),
        ),
      skillRows: this.editor.skillRows
        .map((item) =>
          item.skillsText
            .split(",")
            .map((skill) => skill.trim())
            .filter(Boolean),
        )
        .filter((row) => row.length > 0),
      skillCategories: this.editor.skillCategories
        .map((item) => ({
          label: item.label.trim(),
          value: item.value.trim(),
        }))
        .filter((item) => item.label || item.value),
      projects: this.editor.projects
        .map((item) => ({
          title: item.title.trim(),
          dates: item.dates.trim(),
          bullets: this.parseLines(item.bulletsText),
        }))
        .filter((item) => [item.title, item.dates, ...item.bullets].some(Boolean)),
      aiInnovation: this.parseLines(this.editor.aiInnovationText),
      volunteerExperience: this.parseLines(this.editor.volunteerExperienceText),
      interests: this.parseLines(this.editor.interestsText),
      certificationsAwards: this.editor.certificationsAwards
        .map((item) => ({
          title: item.title.trim(),
          details: item.details.trim(),
        }))
        .filter((item) => item.title || item.details),
      education: educationPayload,
    };
  }

  private normalizeEducation(education: EducationItem | EducationItem[] | undefined): EducationEditorItem[] {
    if (!education) {
      return [this.createEducationEditorItem()];
    }

    const items = Array.isArray(education) ? education : [education];
    const normalized = items
      .map((entry) => ({
        degree: (entry.degree || entry.study || "").trim(),
        institution: (entry.institution || entry.collegeSchool || "").trim(),
        dates: (entry.dates || entry.years || "").trim(),
        location: (entry.location || "").trim(),
      }))
      .filter((entry) => Object.values(entry).some(Boolean));

    return normalized.length ? normalized : [this.createEducationEditorItem()];
  }

  private parseLines(value: string): string[] {
    return value
      .split("\n")
      .map((line) => line.trim())
      .filter(Boolean);
  }

  private formatDate(value: string | null): string {
    if (!value) {
      return "Not built yet";
    }

    return new Date(value).toLocaleString();
  }

  private getErrorMessage(error: unknown): string {
    return error instanceof Error ? error.message : "Something went wrong.";
  }
  private createEmptyEditor(): ResumeEditorState {
    return {
      name: "",
      role: "",
      summary: "",
      contact: [this.createContactItem()],
      experience: [this.createExperienceEditorItem()],
      skillRows: [this.createSkillRowEditorItem()],
      skillCategories: [this.createSkillCategory()],
      projects: [this.createProjectEditorItem()],
      aiInnovationText: "",
      volunteerExperienceText: "",
      interestsText: "",
      certificationsAwards: [this.createAwardItem()],
      educationEntries: [this.createEducationEditorItem()],
    };
  }

  private createContactItem(): ContactItem {
    return { tag: "", value: "" };
  }

  private createExperienceEditorItem(): ExperienceEditorItem {
    return {
      title: "",
      company: "",
      dates: "",
      location: "",
      bulletsText: "",
    };
  }

  private createSkillRowEditorItem(): SkillRowEditorItem {
    return { skillsText: "" };
  }

  private createSkillCategory(): SkillCategory {
    return { label: "", value: "" };
  }

  private createProjectEditorItem(): ProjectEditorItem {
    return {
      title: "",
      dates: "",
      bulletsText: "",
    };
  }

  private createAwardItem(): AwardItem {
    return { title: "", details: "" };
  }

  private createEducationEditorItem(): EducationEditorItem {
    return {
      degree: "",
      institution: "",
      dates: "",
      location: "",
    };
  }
}
