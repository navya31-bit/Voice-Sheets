import assert from "node:assert/strict";
import { describe, it } from "node:test";
import {
  addSheet,
  createInitialWorkbook,
  deleteSheet,
  formatCellValue,
  getCell,
  parseFormula,
  renameSheet,
  setActiveSheet,
  setCellRaw,
  type WorkbookState,
} from "../../packages/engine/src/index.js";

interface GoldenExpectation {
  sheetId: string;
  ref: string;
  expected: string;
}

function assertGoldenWorkbook(
  workbook: WorkbookState,
  expectations: readonly GoldenExpectation[],
): void {
  for (const item of expectations) {
    const sheet = workbook.sheets.find((s) => s.id === item.sheetId);
    assert.ok(sheet, `Expected sheet ${item.sheetId} to exist`);
    const actual = formatCellValue(getCell(sheet, item.ref));
    assert.equal(
      actual,
      item.expected,
      `Mismatch at ${sheet.name}!${item.ref}: expected "${item.expected}", got "${actual}"`,
    );
  }
}

describe("cross-sheet references golden suite", () => {
  it("parses unquoted and quoted cross-sheet cell and range ASTs", () => {
    assert.deepEqual(parseFormula("Sheet2!a1"), {
      type: "cell",
      sheet: "Sheet2",
      ref: "A1",
    });

    assert.deepEqual(parseFormula("'My Sheet'!b2:c5"), {
      type: "range",
      sheet: "My Sheet",
      start: "B2",
      end: "C5",
    });

    assert.deepEqual(parseFormula("'Bob''s Sheet'!d4"), {
      type: "cell",
      sheet: "Bob's Sheet",
      ref: "D4",
    });
  });

  it("evaluates golden fixture with cross-sheet math, SUM/AVERAGE/IF, and quoted names", () => {
    let wb = createInitialWorkbook(); // sheet-1: Sheet1
    wb = addSheet(wb, "Inputs"); // sheet-2
    wb = addSheet(wb, "My Sheet"); // sheet-3
    wb = addSheet(wb, "Bob's Data"); // sheet-4

    // Populate Inputs (sheet-2)
    wb = setActiveSheet(wb, "sheet-2");
    wb = setCellRaw(wb, "A1", "10");
    wb = setCellRaw(wb, "A2", "20");
    wb = setCellRaw(wb, "B1", "30");
    wb = setCellRaw(wb, "B2", "40");
    wb = setCellRaw(wb, "A3", "label");
    wb = setCellRaw(wb, "B3", "true");

    // Populate My Sheet (sheet-3)
    wb = setActiveSheet(wb, "sheet-3");
    wb = setCellRaw(wb, "A1", "5");
    wb = setCellRaw(wb, "A2", "15");
    wb = setCellRaw(wb, "B1", "=Inputs!A1 * 2");

    // Populate Bob's Data (sheet-4)
    wb = setActiveSheet(wb, "sheet-4");
    wb = setCellRaw(wb, "C1", "=SUM('My Sheet'!A1:A2)");

    // Summary formulas on Sheet1 (sheet-1)
    wb = setActiveSheet(wb, "sheet-1");
    wb = setCellRaw(wb, "A1", "=Inputs!A1 + 'My Sheet'!A2");
    wb = setCellRaw(wb, "A2", "=SUM(Inputs!A1:B3)");
    wb = setCellRaw(wb, "A3", "=AVERAGE(Inputs!A1:B2)");
    wb = setCellRaw(
      wb,
      "A4",
      '=IF(SUM(\'My Sheet\'!A1:B1) > 20, "over", "under")',
    );
    wb = setCellRaw(wb, "A5", "='Bob''s Data'!C1 * 3");
    wb = setCellRaw(wb, "A6", "=inputs!b2 - 'my sheet'!a1");

    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-3", ref: "B1", expected: "20" },
      { sheetId: "sheet-4", ref: "C1", expected: "20" },
      { sheetId: "sheet-1", ref: "A1", expected: "25" },
      { sheetId: "sheet-1", ref: "A2", expected: "100" },
      { sheetId: "sheet-1", ref: "A3", expected: "25" },
      { sheetId: "sheet-1", ref: "A4", expected: "over" },
      { sheetId: "sheet-1", ref: "A5", expected: "60" },
      { sheetId: "sheet-1", ref: "A6", expected: "35" },
    ]);

    // Editing Inputs!A1 propagates across My Sheet -> Sheet1
    wb = setCellRaw(wb, "A1", "50", "sheet-2");
    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-3", ref: "B1", expected: "100" },
      { sheetId: "sheet-1", ref: "A1", expected: "65" },
      { sheetId: "sheet-1", ref: "A2", expected: "140" },
      { sheetId: "sheet-1", ref: "A3", expected: "35" },
      { sheetId: "sheet-1", ref: "A4", expected: "over" },
    ]);
  });

  it("returns #REF! for non-existent and deleted sheets and recovers when re-added or renamed", () => {
    let wb = createInitialWorkbook(); // sheet-1: Sheet1
    wb = addSheet(wb, "Sheet2"); // sheet-2
    wb = setCellRaw(wb, "A1", "42", "sheet-2");
    wb = setCellRaw(wb, "A2", "8", "sheet-2");

    wb = setCellRaw(wb, "A1", "=Sheet2!A1 + 8", "sheet-1");
    wb = setCellRaw(wb, "A2", "=SUM(Sheet2!A1:A2)", "sheet-1");
    wb = setCellRaw(wb, "A3", "=Sheet1!A1 * 2", "sheet-1");
    wb = setCellRaw(wb, "B1", "=MissingSheet!A1", "sheet-1");
    wb = setCellRaw(wb, "B2", "=SUM('No Such Sheet'!A1:B2)", "sheet-1");

    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "50" },
      { sheetId: "sheet-1", ref: "A2", expected: "50" },
      { sheetId: "sheet-1", ref: "A3", expected: "100" },
      { sheetId: "sheet-1", ref: "B1", expected: "#REF!" },
      { sheetId: "sheet-1", ref: "B2", expected: "#REF!" },
    ]);

    // Deleting Sheet2 turns A1, A2, and downstream A3 into #REF!
    wb = deleteSheet(wb, "sheet-2");
    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "#REF!" },
      { sheetId: "sheet-1", ref: "A2", expected: "#REF!" },
      { sheetId: "sheet-1", ref: "A3", expected: "#REF!" },
    ]);

    // Adding a sheet named Sheet2 and populating A1 resolves #REF!
    wb = addSheet(wb, "Sheet2");
    const newSheet2Id = wb.activeSheetId;
    wb = setCellRaw(wb, "A1", "12", newSheet2Id);
    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "20" },
      { sheetId: "sheet-1", ref: "A2", expected: "12" },
      { sheetId: "sheet-1", ref: "A3", expected: "40" },
    ]);

    // Renaming Sheet2 away breaks references with #REF!, renaming back restores them
    wb = renameSheet(wb, newSheet2Id, "Archive");
    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "#REF!" },
      { sheetId: "sheet-1", ref: "A3", expected: "#REF!" },
    ]);
    wb = renameSheet(wb, newSheet2Id, "Sheet2");
    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "20" },
      { sheetId: "sheet-1", ref: "A3", expected: "40" },
    ]);
  });

  it("detects cross-sheet direct, multi-sheet, and range cycles as #CYCLE! and recovers when broken", () => {
    let wb = createInitialWorkbook(); // sheet-1: Sheet1
    wb = addSheet(wb, "Sheet2"); // sheet-2
    wb = addSheet(wb, "Summary Sheet"); // sheet-3

    // 3-sheet cycle: Sheet1!A1 -> Sheet2!B1 -> 'Summary Sheet'!C1 -> Sheet1!A1
    // plus downstream Sheet1!D1 -> 'Summary Sheet'!C1 + 10
    wb = setCellRaw(wb, "A1", "=Sheet2!B1 + 1", "sheet-1");
    wb = setCellRaw(wb, "B1", "='Summary Sheet'!C1 + 1", "sheet-2");
    wb = setCellRaw(wb, "C1", "=Sheet1!A1 + 1", "sheet-3");
    wb = setCellRaw(wb, "D1", "='Summary Sheet'!C1 + 10", "sheet-1");

    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "#CYCLE!" },
      { sheetId: "sheet-2", ref: "B1", expected: "#CYCLE!" },
      { sheetId: "sheet-3", ref: "C1", expected: "#CYCLE!" },
      { sheetId: "sheet-1", ref: "D1", expected: "#CYCLE!" },
    ]);

    // Break the cycle by replacing Sheet1!A1 with a literal
    wb = setCellRaw(wb, "A1", "5", "sheet-1");
    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "A1", expected: "5" },
      { sheetId: "sheet-3", ref: "C1", expected: "6" },
      { sheetId: "sheet-2", ref: "B1", expected: "7" },
      { sheetId: "sheet-1", ref: "D1", expected: "16" },
    ]);

    // Cross-sheet range cycle: Sheet1!E1 = SUM(Sheet2!A1:A3), Sheet2!A2 = Sheet1!E1
    wb = setCellRaw(wb, "A1", "10", "sheet-2");
    wb = setCellRaw(wb, "E1", "=SUM(Sheet2!A1:A3)", "sheet-1");
    wb = setCellRaw(wb, "A2", "=Sheet1!E1", "sheet-2");

    assertGoldenWorkbook(wb, [
      { sheetId: "sheet-1", ref: "E1", expected: "#CYCLE!" },
      { sheetId: "sheet-2", ref: "A2", expected: "#CYCLE!" },
    ]);
  });
});
