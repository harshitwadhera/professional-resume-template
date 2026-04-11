import { CommonModule } from "@angular/common";
import { Component, EventEmitter, Input, Output } from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./highlights-section.component.html";
import type { ResumeEditorState } from "../../models/resume.model";

@Component({
  selector: "app-highlights-section",
  standalone: true,
  imports: [CommonModule, FormsModule],
  template,
})
export class HighlightsSectionComponent {
  @Input({ required: true }) editor!: ResumeEditorState;
  @Output() changed = new EventEmitter<void>();

  markChanged(): void {
    this.changed.emit();
  }
}
