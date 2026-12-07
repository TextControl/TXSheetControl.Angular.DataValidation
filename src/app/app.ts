import { Component, OnInit, signal } from "@angular/core";
import { TXSheetControlComponent } from "@txtextcontrol/tx-sheet-control/angular";
import {
  StreamType,
  type Spreadsheet,
  type SpreadsheetOptions,
} from "@txtextcontrol/tx-sheet-control";
import { purchaseOrder, validation, protect } from "./models.js";
@Component({
  selector: "app-root",
  standalone: true,
  imports: [TXSheetControlComponent],
  templateUrl: "./app.html",
  styleUrl: "./app.css",
})
export class App implements OnInit {
  readonly options = signal<SpreadsheetOptions | null>(null);
  readonly status = signal("Starting editor…");
  readonly ready = signal(false);
  readonly names = signal<string[]>([]);
  private editor?: Spreadsheet;
  async ngOnInit() {
    try {
      const response = await fetch(
        new URL("tx-sheet-control-license.txt", document.baseURI),
      );
      if (!response.ok) throw new Error("Provide your TX Sheet license.");
      this.options.set({
        license: await response.text(),
        height: "fill",
        theme: "light",
        locale: "en-US",
        rows: 100,
        columns: 20,
        fontCatalogURL: new URL(
          "assets/sheet/fonts/catalog.json",
          document.baseURI,
        ).href,
        fontBaseURL: new URL("assets/sheet/fonts/", document.baseURI).href,
        areas: {
          ribbon: true,
          formulaBar: true,
          sheetTabs: true,
          statusBar: true,
        },
        ribbon: { layout: "compact" },
      });
    } catch (error) {
      this.onError(error);
    }
  }
  async onReady(editor: Spreadsheet) {
    this.editor = editor;
    this.ready.set(true);
    const sheet = purchaseOrder(editor.workbook);
    validation(sheet);
    this.status.set("Ready. Select a green cell to see its input message.");
  }
  onError(error: unknown) {
    this.status.set(error instanceof Error ? error.message : String(error));
  }
  async loadUrl() {
    try {
      const response = await fetch(
        new URL("sales-report.xlsx", document.baseURI),
      );
      if (!response.ok)
        throw new Error("Workbook download failed (" + response.status + ").");
      await this.load(await response.arrayBuffer());
    } catch (error) {
      this.onError(error);
    }
  }
  async openFile(input: HTMLInputElement) {
    try {
      const file = input.files?.[0];
      if (!file) return;
      if (file.size > 10 * 1024 * 1024)
        throw new Error("Choose a workbook smaller than 10 MB.");
      await this.load(await file.arrayBuffer());
    } catch (error) {
      this.onError(error);
    } finally {
      input.value = "";
    }
  }
  private async load(bytes: ArrayBuffer) {
    if (!this.editor) return;
    const result = await this.editor.load(bytes, StreamType.SpreadsheetML);
    const names: string[] = [];
    for (let i = 0; i < this.editor.workbook.sheets.count; i++) {
      const sheet = this.editor.workbook.sheets.at(i);
      sheet.range("A1:T100").format({ locked: true });
      sheet.protection.protect({
        allowSelectLockedCells: true,
        allowSelectUnlockedCells: true,
        allowFormatCells: false,
        allowInsertRows: false,
        allowDeleteRows: false,
      });
      names.push(sheet.name);
    }
    this.names.set(names);
    this.status.set(
      "Viewer ready · " +
        names.length +
        " worksheets · " +
        result.warnings.length +
        " import warnings",
    );
  }
  selectSheet(event: Event) {
    this.editor?.ui.selectSheet(
      this.editor.workbook.sheets.at(
        Number((event.target as HTMLSelectElement).value),
      ),
    );
  }
  selectInput() {
    if (this.editor)
      this.editor.ui.selectRange(this.editor.workbook.sheets.at(0).range("B5"));
  }
  check() {
    if (!this.editor) return;
    const sheet = this.editor.workbook.sheets.at(0);
    const invalid = [
      "B5",
      "C5",
      "D5",
      "B6",
      "C6",
      "D6",
      "B7",
      "C7",
      "D7",
    ].filter((address) => sheet.validation.check(address).length > 0);
    this.status.set(
      invalid.length
        ? "Invalid inputs: " + invalid.join(", ")
        : "All purchase-order inputs satisfy their rules.",
    );
  }
  async exportXlsx() {
    try {
      if (!this.editor) return;
      const bytes = await this.editor.save(StreamType.SpreadsheetML);
      const url = URL.createObjectURL(new Blob([bytes as BlobPart]));
      const link = Object.assign(document.createElement("a"), {
        href: url,
        download: "purchase-order.xlsx",
      });
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      this.status.set("Workbook exported with its validation rules.");
    } catch (error) {
      this.onError(error);
    }
  }
}
