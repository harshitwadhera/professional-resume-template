export interface ContactItem {
  tag: string;
  value: string;
}

export interface ExperienceItem {
  title: string;
  company: string;
  dates: string;
  location: string;
  bullets: string[];
}

export interface SkillCategory {
  label: string;
  value: string;
}

export interface ProjectItem {
  title: string;
  dates: string;
  bullets: string[];
}

export interface AwardItem {
  title: string;
  details: string;
}

export interface EducationItem {
  degree?: string;
  institution?: string;
  dates?: string;
  location?: string;
  study?: string;
  collegeSchool?: string;
  years?: string;
}

export interface ResumeData {
  name: string;
  role: string;
  summary: string;
  contact: ContactItem[];
  experience: ExperienceItem[];
  skillRows: string[][];
  skillCategories: SkillCategory[];
  projects: ProjectItem[];
  aiInnovation: string[];
  volunteerExperience: string[];
  interests: string[];
  certificationsAwards: AwardItem[];
  education: EducationItem | EducationItem[];
}

export interface ScriptInfo {
  path: string;
  template: TemplateInfo;
}

export interface ResumeResponse {
  path: string;
  resume: ResumeData;
}

export interface SaveResumeResponse {
  ok: boolean;
  path: string;
  timing: {
    totalMs: number;
    writeMs: number;
  };
}

export interface TemplateInfo {
  key: string;
  label: string;
  description?: string;
}

export interface TemplatesResponse {
  templates: TemplateInfo[];
}

export interface MetaResponse {
  template: TemplateInfo;
  scriptPath: string;
  resumePath: string;
  outputPath: string;
  outputFileName: string;
  outputExists: boolean;
  outputModifiedAt: string | null;
  outputSize: number | null;
}

export interface BuildResponse {
  ok: boolean;
  template: TemplateInfo;
  build: {
    builderKey?: string;
    builderLabel?: string;
    stdout: string;
    stderr: string;
  };
  outputPath: string;
  outputFileName: string;
}

export interface ExperienceEditorItem {
  title: string;
  company: string;
  dates: string;
  location: string;
  bulletsText: string;
}

export interface ProjectEditorItem {
  title: string;
  dates: string;
  bulletsText: string;
}

export interface SkillRowEditorItem {
  skillsText: string;
}

export interface EducationEditorItem {
  degree: string;
  institution: string;
  dates: string;
  location: string;
}

export interface ResumeEditorState {
  name: string;
  role: string;
  summary: string;
  contact: ContactItem[];
  experience: ExperienceEditorItem[];
  skillRows: SkillRowEditorItem[];
  skillCategories: SkillCategory[];
  projects: ProjectEditorItem[];
  aiInnovationText: string;
  volunteerExperienceText: string;
  interestsText: string;
  certificationsAwards: AwardItem[];
  educationEntries: EducationEditorItem[];
}
