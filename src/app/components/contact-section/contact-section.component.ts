import { CommonModule } from "@angular/common";
import { Component, EventEmitter, Input, Output } from "@angular/core";
import { FormsModule } from "@angular/forms";

import template from "./contact-section.component.html";
import type { ContactItem } from "../../models/resume.model";

@Component({
  selector: "app-contact-section",
  standalone: true,
  imports: [CommonModule, FormsModule],
  template,
})
export class ContactSectionComponent {
  @Input({ required: true }) items!: ContactItem[];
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
