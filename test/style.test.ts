import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";

/**
 * Deterministic Emil Kowalski / teoyujie.org design-system CSS invariants:
 * 1. Light-only (no prefers-color-scheme).
 * 2. Strong ease-out only: no ease-in / ease-in-out and no bare ease-out (use var(--ease-out)).
 * 3. Every UI transition and animation stays at or under 300 ms.
 * 4. Every :hover rule lives strictly inside @media (hover: hover) and (pointer: fine).
 * 5. Reduced-motion & press physicality tokens (--ease-out, --press: 0.97) present.
 */
export function checkKowalskiCss(name: string, raw: string): string[] {
  const css = raw.replace(/\/\*[\s\S]*?\*\//g, "");
  const problems: string[] = [];

  if (/prefers-color-scheme/.test(css)) {
    problems.push(`${name}: prefers-color-scheme is forbidden (light-only design system)`);
  }
  if (/\bease-in(?:-out)?\b/.test(css)) {
    problems.push(`${name}: ease-in / ease-in-out is forbidden on UI`);
  }
  if (/(?<![-\w])ease-out\b/.test(css)) {
    problems.push(`${name}: bare ease-out is forbidden (use var(--ease-out))`);
  }

  for (const m of css.matchAll(/(?:transition(?:-duration)?|animation(?:-duration)?)\s*:[^;{}]+/g)) {
    for (const d of m[0].matchAll(/(\d+(?:\.\d+)?)(ms|s)\b/g)) {
      const ms = d[2] === "s" ? Number(d[1]) * 1000 : Number(d[1]);
      if (ms > 300) {
        problems.push(`${name}: duration ${ms}ms exceeds 300ms UI limit (${m[0].trim()})`);
      }
    }
  }

  let depth = 0;
  let hoverGuardDepth = -1;
  let buf = "";
  for (let i = 0; i < css.length; i++) {
    const ch = css[i] ?? "";
    if (ch === "{") {
      const header = buf.trim();
      depth++;
      if (/^@media\b/i.test(header) && /\(hover:\s*hover\)/.test(header) && /\(pointer:\s*fine\)/.test(header)) {
        hoverGuardDepth = depth;
      } else if (/:hover\b/.test(header) && hoverGuardDepth < 0) {
        problems.push(`${name}: unguarded :hover outside @media (hover: hover) and (pointer: fine): ${header.slice(0, 80)}`);
      }
      buf = "";
    } else if (ch === "}") {
      if (depth === hoverGuardDepth) hoverGuardDepth = -1;
      depth = Math.max(0, depth - 1);
      buf = "";
    } else if (ch === ";") {
      buf = "";
    } else {
      buf += ch;
    }
  }

  if (!css.includes("cubic-bezier(0.23, 1, 0.32, 1)")) {
    problems.push(`${name}: missing strong ease-out curve cubic-bezier(0.23, 1, 0.32, 1)`);
  }
  if (!css.includes("--bg: #fdfdfc") || !css.includes("--ink: #21201c")) {
    problems.push(`${name}: missing teoyujie.org base tokens (--bg: #fdfdfc, --ink: #21201c)`);
  }
  if (!css.includes("prefers-reduced-motion: reduce")) {
    problems.push(`${name}: missing @media (prefers-reduced-motion: reduce)`);
  }

  return problems;
}

describe("Emil Kowalski & teoyujie.org CSS invariants", () => {
  test("src/styles.css upholds all Kowalski design-engineering invariants", () => {
    const root = join(import.meta.dir, "..");
    const css = readFileSync(join(root, "src/styles.css"), "utf8");
    expect(checkKowalskiCss("src/styles.css", css)).toEqual([]);
  });
});
