import { CommonModule } from "@angular/common";
import { Component, EventEmitter, Input, Output } from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./education-section.component.html";
import type { EducationEditorItem } from "../../models/resume.model";

@Component({
  selector: "app-education-section",
  standalone: true,
  imports: [CommonModule, FormsModule],
  template,
})
export class EducationSectionComponent {
  @Input({ required: true }) items!: EducationEditorItem[];
  @Output() addItem = new EventEmitter<void>();
  @Output() removeItem = new EventEmitter<number>();
  @Output() changed = new EventEmitter<void>();

  trackByIndex(index: number): number {
    return index;
  }

  onAdd(): void {
    this.addItem.emit();
  }

  onRemove(index: number): void {
    this.removeItem.emit(index);
  }

  markChanged(): void {
    this.changed.emit();
  }
}
