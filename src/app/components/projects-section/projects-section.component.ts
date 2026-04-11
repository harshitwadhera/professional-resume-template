import { CommonModule } from "@angular/common";
import { Component, EventEmitter, Input, Output } from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./projects-section.component.html";
import type { ProjectEditorItem } from "../../models/resume.model";

@Component({
  selector: "app-projects-section",
  standalone: true,
  imports: [CommonModule, FormsModule],
  template,
})
export class ProjectsSectionComponent {
  @Input({ required: true }) items!: ProjectEditorItem[];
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
