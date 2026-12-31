import type { XmlNode } from "../xml";
import type { ReadLimits } from "../read-limits";
import { NS } from "./ns";

/**
 * The text of a cell or annotation: its paragraphs, one line each. Mirrors PHP
 * `Reader\Ods\OdsText`.
 *
 * A paragraph is mixed content — runs, links, `text:s` for extra spaces,
 * `text:tab`, `text:line-break` — and its meaning depends on ORDER, so it is
 * walked through `content`. Inside a paragraph, elements are matched by local
 * name, as the PHP reader matches them.
 *
 * White space follows ODF 1.3 §6.1.2, the way LibreOffice applies it: a run of
 * space, tab, CR and LF characters is ONE space, and white space at the start of
 * a paragraph or straight after another collapsed space is dropped. `text:s` is
 * never collapsed.
 */

/** Elements whose text is not part of the paragraph (a note, a comment). */
const SKIPPED = new Set(["annotation", "note"]);

/** The most one count is read as: past every limit, and still an exact number. */
const MANY = 1e15;

interface State {
  limits: ReadLimits | null;
  out: string;
  ignoreSpace: boolean;
}

/**
 * The `text:p` / `text:h` children joined with "\n", or null when there are none.
 * The spaces a `text:s` stands for are counted against `limits` before they are
 * made: thirty bytes can ask for any number of them.
 */
export function paragraphs(node: XmlNode, limits: ReadLimits | null = null): string | null {
  const lines: string[] = [];
  for (const c of node.children) {
    if (c.ns === NS.TEXT && (c.name === "p" || c.name === "h")) lines.push(paragraph(c, limits));
  }
  return lines.length === 0 ? null : lines.join("\n");
}

export function paragraph(p: XmlNode, limits: ReadLimits | null = null): string {
  const state: State = { limits, out: "", ignoreSpace: true };
  walk(p, state);
  return state.out;
}

function walk(node: XmlNode, state: State): void {
  for (const item of node.content ?? []) {
    if (typeof item === "string") {
      appendCharacters(state, item);
      continue;
    }
    if (SKIPPED.has(item.name)) continue;

    if (item.name === "s") {
      const c = item.attrs["c"];
      const count = Math.min(MANY, Math.max(1, c !== undefined && /^\d+$/.test(c) ? parseInt(c, 10) : 1));
      if (count > 1) state.limits?.repeatedText(count);
      state.out += " ".repeat(count);
      state.ignoreSpace = false;
    } else if (item.name === "tab") {
      state.out += "\t";
      state.ignoreSpace = false;
    } else if (item.name === "line-break") {
      state.out += "\n";
      state.ignoreSpace = false;
    }
    walk(item, state);
  }
}

function appendCharacters(state: State, chars: string): void {
  // Bound temporary replacements and append whole runs, not a rope per letter.
  for (let at = 0; at < chars.length; at += 65536) {
    let chunk = chars.slice(at, at + 65536).replace(/[ \t\n\r]+/g, " ");
    if (state.ignoreSpace && chunk.startsWith(" ")) chunk = chunk.slice(1);
    if (chunk === "") continue;
    state.out += chunk;
    state.ignoreSpace = chunk.endsWith(" ");
  }
}
