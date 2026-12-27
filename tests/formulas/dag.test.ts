import assert from "node:assert/strict";
import { describe, it } from "node:test";
import {
  buildDependencyGraph,
  computeEvaluationPlan,
  createInitialWorkbook,
  extractFormulaDependencies,
  getActiveSheet,
  getCell,
  setCellRaw,
} from "../../packages/engine/src/index.js";

describe("dependency graph and recalculation", () => {
  it("extracts deduplicated cell and range dependencies while ignoring strings", () => {
    assert.deepEqual(extractFormulaDependencies("=A1 + B2 + a1"), ["A1", "B2"]);
    assert.deepEqual(extractFormulaDependencies("=SUM(A1:B2) + C1"), [
      "A1",
      "B1",
      "A2",
      "B2",
      "C1",
    ]);
    assert.deepEqual(extractFormulaDependencies('="A1" & B1'), []); // invalid '&' returns []
    assert.deepEqual(extractFormulaDependencies('="A1"'), []);
    assert.deepEqual(extractFormulaDependencies("plain text"), []);
  });

  it("computes topological recalculation order for A1 -> B1 -> C1", () => {
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "C1", "=B1 + 5");
    wb = setCellRaw(wb, "B1", "=A1 * 2");
    wb = setCellRaw(wb, "A1", "10");

    const sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "A1")?.value, 10);
    assert.equal(getCell(sheet, "B1")?.value, 20);
    assert.equal(getCell(sheet, "C1")?.value, 25);

    const graph = buildDependencyGraph(sheet.cells);
    const plan = computeEvaluationPlan(graph, ["C1", "B1", "A1"]);
    assert.deepEqual(plan.order, ["A1", "B1", "C1"]);
    assert.equal(plan.cyclicRefs.size, 0);
  });

  it("recalculates diamond dependencies and range formulas on upstream edits", () => {
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "4");
    wb = setCellRaw(wb, "B1", "=A1 + 1");
    wb = setCellRaw(wb, "C1", "=A1 * 3");
    wb = setCellRaw(wb, "D1", "=B1 + C1");
    wb = setCellRaw(wb, "E1", "=SUM(A1:D1)");

    let sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "D1")?.value, 17); // 5 + 12
    assert.equal(getCell(sheet, "E1")?.value, 38); // 4 + 5 + 12 + 17

    wb = setCellRaw(wb, "A1", "10");
    sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "B1")?.value, 11);
    assert.equal(getCell(sheet, "C1")?.value, 30);
    assert.equal(getCell(sheet, "D1")?.value, 41);
    assert.equal(getCell(sheet, "E1")?.value, 92); // 10 + 11 + 30 + 41
  });

  it("detects direct and indirect circular references as #CYCLE!", () => {
    // Direct self-reference
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "=A1 + 1");
    assert.equal(getCell(getActiveSheet(wb), "A1")?.error, "#CYCLE!");

    // Indirect 3-cell cycle (A1 -> B1 -> C1 -> A1) + downstream D1
    wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "5");
    wb = setCellRaw(wb, "B1", "=A1 + 1");
    wb = setCellRaw(wb, "C1", "=B1 + 1");
    wb = setCellRaw(wb, "D1", "=C1 * 2");
    assert.equal(getCell(getActiveSheet(wb), "D1")?.value, 14);

    wb = setCellRaw(wb, "A1", "=C1");
    let sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "A1")?.error, "#CYCLE!");
    assert.equal(getCell(sheet, "B1")?.error, "#CYCLE!");
    assert.equal(getCell(sheet, "C1")?.error, "#CYCLE!");
    assert.equal(getCell(sheet, "D1")?.error, "#CYCLE!");

    // Breaking the cycle restores valid values across all dependents
    wb = setCellRaw(wb, "A1", "2");
    sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "A1")?.error, undefined);
    assert.equal(getCell(sheet, "A1")?.value, 2);
    assert.equal(getCell(sheet, "B1")?.value, 3);
    assert.equal(getCell(sheet, "C1")?.value, 4);
    assert.equal(getCell(sheet, "D1")?.value, 8);
  });

  it("propagates and recovers from #DIV/0! across dependents", () => {
    let wb = createInitialWorkbook();
    wb = setCellRaw(wb, "A1", "0");
    wb = setCellRaw(wb, "B1", "=10 / A1");
    wb = setCellRaw(wb, "C1", "=B1 + 5");

    let sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "B1")?.error, "#DIV/0!");
    assert.equal(getCell(sheet, "C1")?.error, "#DIV/0!");

    wb = setCellRaw(wb, "A1", "2");
    sheet = getActiveSheet(wb);
    assert.equal(getCell(sheet, "B1")?.error, undefined);
    assert.equal(getCell(sheet, "B1")?.value, 5);
    assert.equal(getCell(sheet, "C1")?.error, undefined);
    assert.equal(getCell(sheet, "C1")?.value, 10);
  });
});
