import { CommonModule } from "@angular/common";
import { Component, EventEmitter, Input, Output } from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./awards-section.component.html";
import type { AwardItem } from "../../models/resume.model";

@Component({
  selector: "app-awards-section",
  standalone: true,
  imports: [CommonModule, FormsModule],
  template,
})
export class AwardsSectionComponent {
  @Input({ required: true }) items!: AwardItem[];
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
