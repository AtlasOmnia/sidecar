// SPDX-License-Identifier: Apache-2.0
// Regression tests for AtlasOmnia/sidecar#1 (extra blank paragraph) and #2 (paragraph styles and
// direct formatting changed by a text-only edit), against the in-memory Word model.
import { describe, expect, it } from "vitest";
import { executeWordToolInContext } from "../wordTools";
import { planSegmentEdit, planSelectionEdit } from "../selectionEditPlan";
import { FakeWordDocument, type ParagraphSpec } from "./fakeWordDocument";

const SENTINEL_BEFORE: ParagraphSpec = { runs: "Sentinel before" };
const SENTINEL_AFTER: ParagraphSpec = { runs: "Sentinel after" };

function issueOneFixture(): FakeWordDocument {
  return new FakeWordDocument([
    SENTINEL_BEFORE,
    { runs: [{ text: "BOLD 12", bold: true }, { text: " tag" }] },
    { runs: [{ text: "ITALIC 45", italic: true }, { text: " tag" }] },
    SENTINEL_AFTER
  ]);
}

function issueTwoFixture(): FakeWordDocument {
  return new FakeWordDocument([
    SENTINEL_BEFORE,
    { runs: [{ text: "BOLD 12", bold: true }, { text: " tag" }], style: "Heading 1" },
    { runs: [{ text: "ITALIC 45", italic: true }, { text: " tag" }], style: "Heading 2" },
    SENTINEL_AFTER
  ]);
}

async function run(doc: FakeWordDocument, name: string, args: Record<string, unknown>) {
  return JSON.parse(await executeWordToolInContext(name, args, doc.context()));
}

/** The pre-fix implementation: one whole-selection replace. */
function legacyReplace(doc: FakeWordDocument, text: string): void {
  doc.selection.insertText(text, "Replace");
}

const texts = (doc: FakeWordDocument) => doc.describe().map((p) => p.text);
const styles = (doc: FakeWordDocument) => doc.describe().map((p) => p.style);
const bolds = (doc: FakeWordDocument, text: string) => doc.formatOf(text).map((c) => c.bold);
const italics = (doc: FakeWordDocument, text: string) => doc.formatOf(text).map((c) => c.italic);

describe("in-memory Word model reproduces the reported native behaviour (pre-fix code)", () => {
  it("#1: a replacement ending in a paragraph mark adds a blank paragraph", () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag\r");
    legacyReplace(doc, "BOLD 99 tag\r");
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 99 tag", "", "ITALIC 45 tag", "Sentinel after"]);
  });

  it("#1 control: the same range with no trailing mark in the input keeps the paragraph count", () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag\r");
    legacyReplace(doc, "BOLD 99 tag");
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 99 tag", "ITALIC 45 tag", "Sentinel after"]);
  });

  it("#2: replacing across a paragraph mark reassigns the style and spreads direct formatting", () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag\rITALIC 45 tag");
    legacyReplace(doc, "BOLD 99 tag\rITALIC 88 tag");
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 99 tag", "ITALIC 88 tag", "Sentinel after"]);
    expect(styles(doc).slice(1, 3)).toEqual(["Heading 2", "Heading 2"]);
    expect(bolds(doc, "ITALIC 88 tag").every(Boolean)).toBe(true);
    expect(italics(doc, "ITALIC 88").some(Boolean)).toBe(false);
  });
});

describe("replace_selection keeps paragraph marks (#1)", () => {
  it("does not add a blank paragraph when selection and replacement both end in a mark", async () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag\r");
    const result = await run(doc, "replace_selection", { text: "BOLD 99 tag\r" });
    expect(result).toMatchObject({ ok: true, action: "replace_selection", mode: "per_paragraph", trailingMarkPreserved: true });
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 99 tag", "ITALIC 45 tag", "Sentinel after"]);
  });

  it("handles the last paragraph of the document", async () => {
    const doc = issueOneFixture();
    doc.select("Sentinel after\r");
    const result = await run(doc, "replace_selection", { text: "Sentinel changed\r" });
    expect(result.ok).toBe(true);
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 12 tag", "ITALIC 45 tag", "Sentinel changed"]);
  });

  it("does not add a numbered blank item inside a list", async () => {
    const doc = new FakeWordDocument([
      SENTINEL_BEFORE,
      { runs: "First item 1", list: true },
      { runs: "Second item 2", list: true },
      { runs: "Third item 3", list: true },
      SENTINEL_AFTER
    ]);
    doc.select("Second item 2\r");
    const result = await run(doc, "replace_selection", { text: "Second item 22\n" });
    expect(result.ok).toBe(true);
    expect(doc.describe().slice(1, 4)).toEqual([
      { text: "First item 1", style: "Normal", number: 1 },
      { text: "Second item 22", style: "Normal", number: 2 },
      { text: "Third item 3", style: "Normal", number: 3 }
    ]);
  });

  it("also fixes insert_text at the selection, which used the same primitive", async () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag\r");
    const result = await run(doc, "insert_text", { text: "BOLD 99 tag\r", location: "selection" });
    expect(result).toMatchObject({ ok: true, action: "insert_text", location: "selection" });
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 99 tag", "ITALIC 45 tag", "Sentinel after"]);
  });
});

describe("replace_selection keeps styles and direct formatting on text-only edits (#2)", () => {
  it("keeps Heading 1 / Heading 2 and the bold/italic spans across paragraphs", async () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag\rITALIC 45 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 99 tag\rITALIC 88 tag" });
    expect(result).toMatchObject({ ok: true, mode: "per_paragraph", paragraphsEdited: 2, spansReplaced: 2 });
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 99 tag", "ITALIC 88 tag", "Sentinel after"]);
    expect(styles(doc)).toEqual(["Normal", "Heading 1", "Heading 2", "Normal"]);
    expect(bolds(doc, "BOLD 99 tag")).toEqual([true, true, true, true, true, true, true, false, false, false, false]);
    expect(italics(doc, "ITALIC 88 tag")).toEqual([true, true, true, true, true, true, true, true, true, false, false, false, false]);
    expect(bolds(doc, "ITALIC 88 tag").some(Boolean)).toBe(false);
  });

  it("does not spread bold onto a plain suffix in a single-paragraph whole-content edit", async () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 99 tag" });
    expect(result.ok).toBe(true);
    expect(bolds(doc, " tag")).toEqual([false, false, false, false]);
    expect(styles(doc)[1]).toBe("Heading 1");
  });

  it("finds the right span when the changed text repeats inside the paragraph", async () => {
    const doc = new FakeWordDocument([{ runs: [{ text: "1 1 " }, { text: "1", bold: true }, { text: " 1" }] }]);
    doc.select("1 1 1 1");
    const result = await run(doc, "replace_selection", { text: "1 1 2 1" });
    expect(result.ok).toBe(true);
    expect(texts(doc)).toEqual(["1 1 2 1"]);
  });

  it("highlights only the changed span when asked", async () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 99 tag", highlightColor: "yellow" });
    expect(result).toMatchObject({ ok: true, highlighted: true });
    expect(doc.formatOf("BOLD 99 tag").map((c) => Boolean(c.highlight))).toEqual(
      [false, false, false, false, false, true, true, false, false, false, false]);
  });

  it("is a verified no-op when nothing changed", async () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag\rITALIC 45 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 12 tag\rITALIC 45 tag" });
    expect(result).toMatchObject({ ok: true, paragraphsEdited: 0 });
    expect(styles(doc)).toEqual(["Normal", "Heading 1", "Heading 2", "Normal"]);
  });
});

describe("replace_selection structural edits and verification", () => {
  it("adds a paragraph when the replacement really has one more, and checks the count", async () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag\rITALIC 45 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 12 tag\rNEW line\rITALIC 45 tag" });
    expect(result).toMatchObject({ ok: true, mode: "structural", paragraphDelta: 1, verified: ["paragraph_count"] });
    expect(texts(doc)).toEqual(["Sentinel before", "BOLD 12 tag", "NEW line", "ITALIC 45 tag", "Sentinel after"]);
  });

  it("reports failure instead of success when the document does not read back as planned", async () => {
    const doc = issueTwoFixture();
    doc.afterReplace = (d, at) => { d.afterReplace = undefined; d.replace(at, at, "\r"); };
    doc.select("BOLD 12 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 99 tag" });
    expect(result).toMatchObject({ ok: false, error: "replace_postcondition_failed", mutationState: "applied", phase: "readback" });
    expect(result.mismatches).toEqual(expect.arrayContaining([expect.objectContaining({ check: "paragraph_count" })]));
  });

  it("returns the previous selection length from before the edit", async () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag");
    const result = await run(doc, "replace_selection", { text: "BOLD 100 tag" });
    expect(result).toMatchObject({ ok: true, previousLength: 11, insertedLength: 12 });
  });
});

describe("replace_selection failure labels", () => {
  it("labels a host failure before any write as no mutation", async () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag");
    doc.failOnSync = 1;
    expect(await run(doc, "replace_selection", { text: "BOLD 99 tag" }))
      .toMatchObject({ ok: false, error: "word_operation_failed", mutationState: "none" });
    expect(texts(doc)[1]).toBe("BOLD 12 tag");
  });

  it("labels a host failure at the write sync as a possible mutation", async () => {
    const doc = issueTwoFixture();
    doc.select("BOLD 12 tag");
    doc.failOnSync = 4; // read, resolve paragraphs, search, write
    expect(await run(doc, "replace_selection", { text: "BOLD 99 tag" }))
      .toMatchObject({ ok: false, error: "word_operation_failed", phase: "write", mutationState: "unknown" });
  });

  it("labels a structural write failure as a possible mutation", async () => {
    const doc = issueOneFixture();
    doc.select("BOLD 12 tag");
    doc.failOnSync = 2; // read, write (no per-paragraph resolution)
    expect(await run(doc, "replace_selection", { text: "BOLD 12 tag\rmore" }))
      .toMatchObject({ ok: false, phase: "write", mutationState: "unknown" });
  });
});

describe("selection edit planning", () => {
  it("matches a repeated trailing mark to the kept one", () => {
    expect(planSelectionEdit("A\r", "B\r")).toMatchObject({ sameStructure: true, newSegments: ["B"], trailingMarkSelected: true });
    expect(planSelectionEdit("A\r", "B\r\n")).toMatchObject({ sameStructure: true, newSegments: ["B"] });
    expect(planSelectionEdit("A", "B\r")).toMatchObject({ sameStructure: false, paragraphDelta: 1 });
  });

  it("normalizes \\n and \\r\\n line breaks to paragraph marks", () => {
    expect(planSelectionEdit("A\rB", "X\nY").newSegments).toEqual(["X", "Y"]);
    expect(planSelectionEdit("A\rB", "X\r\nY").newSegments).toEqual(["X", "Y"]);
  });

  it("picks the smallest unique changed span", () => {
    expect(planSegmentEdit("BOLD 12 tag", "BOLD 99 tag")).toEqual({ kind: "window", oldWindow: "12", newWindow: "99", prefixLength: 5 });
    expect(planSegmentEdit("a a a", "a b a")).toMatchObject({ kind: "window", oldWindow: " a ", newWindow: " b " });
    expect(planSegmentEdit("same", "same")).toEqual({ kind: "unchanged" });
  });

  it("grows a pure insertion or deletion to a non-empty unique span", () => {
    const insertion = planSegmentEdit("abc", "abXc");
    expect(insertion).toMatchObject({ kind: "window" });
    if (insertion.kind === "window") expect(insertion.oldWindow.length).toBeGreaterThan(0);
    expect(planSegmentEdit("abXc", "abc")).toMatchObject({ kind: "window", newWindow: expect.any(String) });
  });

  it("falls back to the whole paragraph for control characters or very long spans", () => {
    expect(planSegmentEdit("a\tb", "a\tc")).toEqual({ kind: "whole" });
    expect(planSegmentEdit("x".repeat(300), "y".repeat(300))).toEqual({ kind: "whole" });
    expect(planSegmentEdit("", "new")).toEqual({ kind: "whole" });
  });

  it("does not split a surrogate pair", () => {
    const edit = planSegmentEdit("a\u{1F600}b", "a\u{1F601}b");
    expect(edit).toMatchObject({ kind: "window" });
    if (edit.kind === "window") expect(edit.oldWindow).toBe("\u{1F600}");
  });
});
