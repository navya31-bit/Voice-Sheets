import {
  evaluateCellData,
  expandRange,
  FormulaError,
  parseCellRef,
  parseFormula,
  type FormulaNode,
} from "./formula.js";
import type { CellData, CellPrimitive } from "./types.js";

export interface SheetBounds {
  rowCount: number;
  colCount: number;
}

export interface DependencyGraph {
  dependencies: Map<string, string[]>;
  dependents: Map<string, Set<string>>;
}

export interface EvaluationPlan {
  order: string[];
  cyclicRefs: Set<string>;
}

function collectAstDependencies(
  node: FormulaNode,
  seen: Set<string>,
  ordered: string[],
): void {
  const addRef = (ref: string) => {
    if (!seen.has(ref)) {
      seen.add(ref);
      ordered.push(ref);
    }
  };

  switch (node.type) {
    case "number":
    case "string":
    case "boolean":
    case "error":
      return;
    case "cell":
      addRef(node.ref);
      return;
    case "range":
      for (const ref of expandRange(node.start, node.end)) {
        addRef(ref);
      }
      return;
    case "unary":
      collectAstDependencies(node.operand, seen, ordered);
      return;
    case "binary":
      collectAstDependencies(node.left, seen, ordered);
      collectAstDependencies(node.right, seen, ordered);
      return;
    case "call":
      for (const arg of node.args) {
        collectAstDependencies(arg, seen, ordered);
      }
      return;
  }
}

export function extractAstDependencies(node: FormulaNode): string[] {
  const seen = new Set<string>();
  const ordered: string[] = [];
  collectAstDependencies(node, seen, ordered);
  return ordered;
}

export function extractFormulaDependencies(raw: string): string[] {
  if (!raw.startsWith("=")) {
    return [];
  }
  try {
    const ast = parseFormula(raw.slice(1));
    return extractAstDependencies(ast);
  } catch {
    return [];
  }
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
): Record<string, CellData> {
  const nextCells: Record<string, CellData> = { ...sourceCells };

  for (const cyclicRef of plan.cyclicRefs) {
    const source = sourceCells[cyclicRef];
    if (source) {
      nextCells[cyclicRef] = {
        raw: source.raw,
        value: null,
        error: "#CYCLE!",
      };
    }
  }

  const resolveRef = (depRef: string): CellPrimitive => {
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
    nextCells[ref] = evaluateCellData(source.raw, resolveRef);
  }

  return nextCells;
}

export function recalculateAffectedCells(
  rawCells: Record<string, CellData>,
  changedRefs: readonly string[],
  bounds?: SheetBounds,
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
  return evaluatePlanIntoCells(rawCells, plan, bounds);
}

export function recalculateCells(
  rawCells: Record<string, CellData>,
  bounds?: SheetBounds,
): Record<string, CellData> {
  const graph = buildDependencyGraph(rawCells);
  const plan = computeEvaluationPlan(graph, Object.keys(rawCells));
  return evaluatePlanIntoCells(rawCells, plan, bounds);
}
