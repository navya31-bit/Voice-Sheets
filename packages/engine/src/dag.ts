import { areCellFormatsEqual } from "./format.js";
import {
  evaluateCellData,
  expandRange,
  FormulaError,
  parseCellRef,
  parseFormula,
  type FormulaNode,
} from "./formula.js";
import type {
  CellData,
  CellPrimitive,
  SheetData,
  WorkbookState,
} from "./types.js";

export interface SheetBounds {
  rowCount: number;
  colCount: number;
}

export interface CellRefTarget {
  ref: string;
  sheet?: string;
}

export interface DependencyGraph {
  dependencies: Map<string, string[]>;
  dependents: Map<string, Set<string>>;
}

export interface EvaluationPlan {
  order: string[];
  cyclicRefs: Set<string>;
}

function formatTargetKey(target: CellRefTarget): string {
  return target.sheet ? `${target.sheet}!${target.ref}` : target.ref;
}

function collectAstTargetRefs(
  node: FormulaNode,
  seen: Set<string>,
  ordered: CellRefTarget[],
): void {
  const addTarget = (ref: string, sheet?: string) => {
    const key = sheet ? `${sheet.toLowerCase()}!${ref}` : ref;
    if (!seen.has(key)) {
      seen.add(key);
      ordered.push(sheet ? { ref, sheet } : { ref });
    }
  };

  switch (node.type) {
    case "number":
    case "string":
    case "boolean":
    case "error":
      return;
    case "cell":
      addTarget(node.ref, node.sheet);
      return;
    case "range":
      for (const ref of expandRange(node.start, node.end)) {
        addTarget(ref, node.sheet);
      }
      return;
    case "unary":
      collectAstTargetRefs(node.operand, seen, ordered);
      return;
    case "binary":
      collectAstTargetRefs(node.left, seen, ordered);
      collectAstTargetRefs(node.right, seen, ordered);
      return;
    case "call":
      for (const arg of node.args) {
        collectAstTargetRefs(arg, seen, ordered);
      }
      return;
  }
}

export function extractAstRefTargets(node: FormulaNode): CellRefTarget[] {
  const seen = new Set<string>();
  const ordered: CellRefTarget[] = [];
  collectAstTargetRefs(node, seen, ordered);
  return ordered;
}

export function extractFormulaRefTargets(raw: string): CellRefTarget[] {
  if (!raw.startsWith("=")) {
    return [];
  }
  try {
    const ast = parseFormula(raw.slice(1));
    return extractAstRefTargets(ast);
  } catch {
    return [];
  }
}

export function extractAstDependencies(node: FormulaNode): string[] {
  return extractAstRefTargets(node).map(formatTargetKey);
}

export function extractFormulaDependencies(raw: string): string[] {
  return extractFormulaRefTargets(raw).map(formatTargetKey);
}

export function buildDependencyGraph(
  cells: Record<string, CellData>,
): DependencyGraph {
  const dependencies = new Map<string, string[]>();
  const dependents = new Map<string, Set<string>>();

  for (const [ref, cell] of Object.entries(cells)) {
    const deps = extractFormulaDependencies(cell.raw);
    dependencies.set(ref, deps);

    for (const dep of deps) {
      let depSet = dependents.get(dep);
      if (!depSet) {
        depSet = new Set<string>();
        dependents.set(dep, depSet);
      }
      depSet.add(ref);
    }
  }

  return { dependencies, dependents };
}

export function getAffectedCells(
  graph: DependencyGraph,
  startRefs: readonly string[],
): Set<string> {
  const visited = new Set<string>();
  const queue: string[] = [];

  for (const ref of startRefs) {
    if (!visited.has(ref)) {
      visited.add(ref);
      queue.push(ref);
    }
  }

  let head = 0;
  while (head < queue.length) {
    const current = queue[head];
    head += 1;

    const nextRefs = graph.dependents.get(current);
    if (!nextRefs) {
      continue;
    }
    for (const dep of nextRefs) {
      if (!visited.has(dep)) {
        visited.add(dep);
        queue.push(dep);
      }
    }
  }

  return visited;
}

export function computeEvaluationPlan(
  graph: DependencyGraph,
  targetRefs: Iterable<string>,
): EvaluationPlan {
  const targets = new Set(targetRefs);
  let index = 0;
  const indices = new Map<string, number>();
  const lowlink = new Map<string, number>();
  const onStack = new Set<string>();
  const stack: string[] = [];

  const order: string[] = [];
  const cyclicRefs = new Set<string>();

  const strongConnect = (v: string): void => {
    indices.set(v, index);
    lowlink.set(v, index);
    index += 1;
    stack.push(v);
    onStack.add(v);

    const deps = graph.dependencies.get(v) ?? [];
    for (const w of deps) {
      if (!targets.has(w)) {
        continue;
      }
      if (!indices.has(w)) {
        strongConnect(w);
        lowlink.set(v, Math.min(lowlink.get(v)!, lowlink.get(w)!));
      } else if (onStack.has(w)) {
        lowlink.set(v, Math.min(lowlink.get(v)!, indices.get(w)!));
      }
    }

    if (lowlink.get(v) === indices.get(v)) {
      const scc: string[] = [];
      while (true) {
        const w = stack.pop()!;
        onStack.delete(w);
        scc.push(w);
        if (w === v) {
          break;
        }
      }

      if (scc.length > 1) {
        for (const member of scc) {
          cyclicRefs.add(member);
        }
      } else {
        const only = scc[0];
        const selfLoop = (graph.dependencies.get(only) ?? []).includes(only);
        if (selfLoop) {
          cyclicRefs.add(only);
        } else {
          order.push(only);
        }
      }
    }
  };

  for (const ref of targets) {
    if (!indices.has(ref)) {
      strongConnect(ref);
    }
  }

  return { order, cyclicRefs };
}

function isWithinBounds(ref: string, bounds: SheetBounds): boolean {
  const coord = parseCellRef(ref);
  if (!coord) {
    return false;
  }
  return (
    coord.row >= 0 &&
    coord.row < bounds.rowCount &&
    coord.col >= 0 &&
    coord.col < bounds.colCount
  );
}

function evaluatePlanIntoCells(
  sourceCells: Record<string, CellData>,
  plan: EvaluationPlan,
  bounds?: SheetBounds,
  localSheetName?: string,
): Record<string, CellData> {
  const nextCells: Record<string, CellData> = { ...sourceCells };

  for (const cyclicRef of plan.cyclicRefs) {
    const source = sourceCells[cyclicRef];
    if (source) {
      nextCells[cyclicRef] = {
        raw: source.raw,
        value: null,
        error: "#CYCLE!",
        ...(source.format ? { format: source.format } : {}),
      };
    }
  }

  const resolveRef = (depRef: string, sheetName?: string): CellPrimitive => {
    if (
      sheetName !== undefined &&
      (localSheetName === undefined ||
        sheetName.toLowerCase() !== localSheetName.toLowerCase())
    ) {
      throw new FormulaError("#REF!");
    }
    if (bounds && !isWithinBounds(depRef, bounds)) {
      throw new FormulaError("#REF!");
    }
    const dep = nextCells[depRef];
    if (!dep) {
      return null;
    }
    if (dep.error) {
      throw new FormulaError(dep.error);
    }
    return dep.value;
  };

  for (const ref of plan.order) {
    const source = sourceCells[ref];
    if (!source) {
      continue;
    }
    const evaluated = evaluateCellData(source.raw, resolveRef);
    nextCells[ref] = source.format
      ? { ...evaluated, format: source.format }
      : evaluated;
  }

  return nextCells;
}

export function recalculateAffectedCells(
  rawCells: Record<string, CellData>,
  changedRefs: readonly string[],
  bounds?: SheetBounds,
  localSheetName?: string,
): Record<string, CellData> {
  const graph = buildDependencyGraph(rawCells);
  const affected = getAffectedCells(graph, changedRefs);
  const existingAffected: string[] = [];

  for (const ref of affected) {
    if (Object.hasOwn(rawCells, ref)) {
      existingAffected.push(ref);
    }
  }

  if (existingAffected.length === 0) {
    return rawCells;
  }

  const plan = computeEvaluationPlan(graph, existingAffected);
  return evaluatePlanIntoCells(rawCells, plan, bounds, localSheetName);
}

export function recalculateCells(
  rawCells: Record<string, CellData>,
  bounds?: SheetBounds,
  localSheetName?: string,
): Record<string, CellData> {
  const graph = buildDependencyGraph(rawCells);
  const plan = computeEvaluationPlan(graph, Object.keys(rawCells));
  return evaluatePlanIntoCells(rawCells, plan, bounds, localSheetName);
}

export function makeWorkbookCellKey(sheetId: string, cellRef: string): string {
  return `${sheetId}!${cellRef}`;
}

export function parseWorkbookCellKey(
  key: string,
): { sheetId: string; cellRef: string } | null {
  const sep = key.indexOf("!");
  if (sep <= 0 || sep === key.length - 1) {
    return null;
  }
  return {
    sheetId: key.slice(0, sep),
    cellRef: key.slice(sep + 1),
  };
}

export function findSheetByName(
  workbook: WorkbookState,
  sheetName: string,
): SheetData | undefined {
  const exact = workbook.sheets.find((s) => s.name === sheetName);
  if (exact) {
    return exact;
  }
  const lower = sheetName.toLowerCase();
  return workbook.sheets.find((s) => s.name.toLowerCase() === lower);
}

export function buildWorkbookDependencyGraph(
  workbook: WorkbookState,
): DependencyGraph {
  const dependencies = new Map<string, string[]>();
  const dependents = new Map<string, Set<string>>();

  for (const sheet of workbook.sheets) {
    for (const [cellRef, cell] of Object.entries(sheet.cells)) {
      const nodeKey = makeWorkbookCellKey(sheet.id, cellRef);
      const targets = extractFormulaRefTargets(cell.raw);
      const depKeys: string[] = [];
      const seen = new Set<string>();

      for (const target of targets) {
        const targetSheet =
          target.sheet !== undefined
            ? findSheetByName(workbook, target.sheet)
            : sheet;
        if (!targetSheet) {
          continue;
        }
        const depKey = makeWorkbookCellKey(targetSheet.id, target.ref);
        if (!seen.has(depKey)) {
          seen.add(depKey);
          depKeys.push(depKey);

          let depSet = dependents.get(depKey);
          if (!depSet) {
            depSet = new Set<string>();
            dependents.set(depKey, depSet);
          }
          depSet.add(nodeKey);
        }
      }

      dependencies.set(nodeKey, depKeys);
    }
  }

  return { dependencies, dependents };
}

function cellDataEquals(
  a: CellData | undefined,
  b: CellData | undefined,
): boolean {
  if (a === b) {
    return true;
  }
  if (!a || !b) {
    return false;
  }
  return (
    a.raw === b.raw &&
    a.value === b.value &&
    a.error === b.error &&
    areCellFormatsEqual(a.format, b.format)
  );
}

function evaluateWorkbookPlan(
  workbook: WorkbookState,
  plan: EvaluationPlan,
): WorkbookState {
  const sheetById = new Map<string, SheetData>();
  const nextCellsBySheetId = new Map<string, Record<string, CellData>>();
  const changedSheets = new Set<string>();

  for (const sheet of workbook.sheets) {
    sheetById.set(sheet.id, sheet);
    nextCellsBySheetId.set(sheet.id, { ...sheet.cells });
  }

  for (const cyclicKey of plan.cyclicRefs) {
    const parsed = parseWorkbookCellKey(cyclicKey);
    if (!parsed) {
      continue;
    }
    const sheetCells = nextCellsBySheetId.get(parsed.sheetId);
    const source = sheetCells?.[parsed.cellRef];
    if (sheetCells && source) {
      const nextCell: CellData = {
        raw: source.raw,
        value: null,
        error: "#CYCLE!",
        ...(source.format ? { format: source.format } : {}),
      };
      if (!cellDataEquals(source, nextCell)) {
        sheetCells[parsed.cellRef] = nextCell;
        changedSheets.add(parsed.sheetId);
      }
    }
  }

  const createResolver =
    (currentSheet: SheetData) =>
    (depRef: string, sheetName?: string): CellPrimitive => {
      const targetSheet =
        sheetName !== undefined
          ? findSheetByName(workbook, sheetName)
          : currentSheet;
      if (!targetSheet) {
        throw new FormulaError("#REF!");
      }
      if (!isWithinBounds(depRef, targetSheet)) {
        throw new FormulaError("#REF!");
      }
      const targetCells = nextCellsBySheetId.get(targetSheet.id);
      const dep = targetCells?.[depRef];
      if (!dep) {
        return null;
      }
      if (dep.error) {
        throw new FormulaError(dep.error);
      }
      return dep.value;
    };

  for (const nodeKey of plan.order) {
    const parsed = parseWorkbookCellKey(nodeKey);
    if (!parsed) {
      continue;
    }
    const currentSheet = sheetById.get(parsed.sheetId);
    const sheetCells = nextCellsBySheetId.get(parsed.sheetId);
    const source = sheetCells?.[parsed.cellRef];
    if (!currentSheet || !sheetCells || !source) {
      continue;
    }
    const baseEvaluated = evaluateCellData(
      source.raw,
      createResolver(currentSheet),
    );
    const evaluated = source.format
      ? { ...baseEvaluated, format: source.format }
      : baseEvaluated;
    if (!cellDataEquals(source, evaluated)) {
      sheetCells[parsed.cellRef] = evaluated;
      changedSheets.add(parsed.sheetId);
    }
  }

  if (changedSheets.size === 0) {
    return workbook;
  }

  return {
    ...workbook,
    sheets: workbook.sheets.map((sheet) =>
      changedSheets.has(sheet.id)
        ? { ...sheet, cells: nextCellsBySheetId.get(sheet.id) ?? sheet.cells }
        : sheet,
    ),
  };
}

export function recalculateWorkbookAffected(
  workbook: WorkbookState,
  changedKeys: readonly string[],
): WorkbookState {
  const graph = buildWorkbookDependencyGraph(workbook);
  const affected = getAffectedCells(graph, changedKeys);

  const existingKeys = new Set<string>();
  for (const sheet of workbook.sheets) {
    for (const cellRef of Object.keys(sheet.cells)) {
      existingKeys.add(makeWorkbookCellKey(sheet.id, cellRef));
    }
  }

  const targetKeys: string[] = [];
  for (const key of affected) {
    if (existingKeys.has(key)) {
      targetKeys.push(key);
    }
  }

  if (targetKeys.length === 0) {
    return workbook;
  }

  const plan = computeEvaluationPlan(graph, targetKeys);
  return evaluateWorkbookPlan(workbook, plan);
}

export function recalculateWorkbook(workbook: WorkbookState): WorkbookState {
  const graph = buildWorkbookDependencyGraph(workbook);
  const allKeys: string[] = [];

  for (const sheet of workbook.sheets) {
    for (const cellRef of Object.keys(sheet.cells)) {
      allKeys.push(makeWorkbookCellKey(sheet.id, cellRef));
    }
  }

  if (allKeys.length === 0) {
    return workbook;
  }

  const plan = computeEvaluationPlan(graph, allKeys);
  return evaluateWorkbookPlan(workbook, plan);
}
