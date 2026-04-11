import { CommonModule } from "@angular/common";
import { Component, EventEmitter, Input, Output } from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./skills-section.component.html";
import type { SkillCategory, SkillRowEditorItem } from "../../models/resume.model";

@Component({
  selector: "app-skills-section",
  standalone: true,
  imports: [CommonModule, FormsModule],
  template,
})
export class SkillsSectionComponent {
  @Input({ required: true }) skillRows!: SkillRowEditorItem[];
  @Input({ required: true }) skillCategories!: SkillCategory[];
  @Output() addSkillRow = new EventEmitter<void>();
  @Output() removeSkillRow = new EventEmitter<number>();
  @Output() addSkillCategory = new EventEmitter<void>();
  @Output() removeSkillCategory = new EventEmitter<number>();
  @Output() changed = new EventEmitter<void>();

  trackByIndex(index: number): number {
    return index;
  }

  markChanged(): void {
    this.changed.emit();
  }
}
