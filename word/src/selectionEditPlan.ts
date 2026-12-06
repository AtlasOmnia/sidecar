// SPDX-License-Identifier: Apache-2.0
// Pure planning for text-only selection replacement (no Office.js here).
//
// Word's Range.insertText(text, "Replace") over a whole multi-paragraph selection deletes the
// paragraph marks inside the range (merging paragraph styles), keeps a selected trailing mark
// (so a replacement that also ends in a mark adds a blank paragraph), and gives the whole
// insertion the formatting of the first replaced character. When the paragraph structure is
// unchanged, the selection is therefore edited paragraph by paragraph, replacing only the
// smallest uniquely findable changed span and never a paragraph mark.

export const MAX_WINDOW_LENGTH = 255; // Word search bound (UTF-16 units)

export type SelectionEditPlan = {
  /** The selection ended in a paragraph mark; that mark is preserved, never re-inserted. */
  trailingMarkSelected: boolean;
  /** Paragraph contents of the selection, excluding a selected trailing mark. */
  oldSegments: string[];
  /** Replacement paragraph contents, line breaks normalized to "\r". */
  newSegments: string[];
  /** Same number of paragraphs before and after: edit per paragraph. */
  sameStructure: boolean;
  /** Text for a structural (single) replacement: normalized, a duplicate trailing mark removed. */
  structuralText: string;
  /** Expected change in the document's paragraph count. */
  paragraphDelta: number;
};

const BREAK = /\r\n|\r|\n/g;

export function planSelectionEdit(selectedText: string, replacement: string): SelectionEditPlan {
  const trailingMarkSelected = selectedText.endsWith("\r");
  const oldBody = trailingMarkSelected ? selectedText.slice(0, -1) : selectedText;
  let newBody = replacement.replace(BREAK, "\r");
  // A selected trailing mark is kept by Word itself. A replacement that repeats it would add an
  // empty paragraph (AtlasOmnia/sidecar#1), so it is matched to the kept mark instead.
  if (trailingMarkSelected && newBody.endsWith("\r")) newBody = newBody.slice(0, -1);
  const oldSegments = oldBody.split("\r");
  const newSegments = newBody.split("\r");
  return {
    trailingMarkSelected,
    oldSegments,
    newSegments,
    sameStructure: oldSegments.length === newSegments.length,
    structuralText: newBody,
    paragraphDelta: newSegments.length - oldSegments.length
  };
}

export type SegmentEdit =
  | { kind: "unchanged" }
  /** Replace the unique occurrence of oldWindow (at prefixLength) with newWindow. */
  | { kind: "window"; oldWindow: string; newWindow: string; prefixLength: number }
  /** No safe window: replace this paragraph's selected content as a whole (marks still untouched). */
  | { kind: "whole" };

const CONTROL = /[\u0000-\u001f\u007f-\u009f\u2028\u2029]/;

function occurrences(haystack: string, needle: string): number {
  let count = 0;
  for (let at = haystack.indexOf(needle); at !== -1; at = haystack.indexOf(needle, at + 1)) count += 1;
  return count;
}

export function planSegmentEdit(oldText: string, newText: string): SegmentEdit {
  if (oldText === newText) return { kind: "unchanged" };
  if (oldText.length === 0 || CONTROL.test(oldText) || CONTROL.test(newText)) return { kind: "whole" };

  const limit = Math.min(oldText.length, newText.length);
  let prefix = 0;
  while (prefix < limit && oldText[prefix] === newText[prefix]) prefix += 1;
  let suffix = 0;
  while (suffix < limit - prefix && oldText[oldText.length - 1 - suffix] === newText[newText.length - 1 - suffix]) suffix += 1;
  // Never split a surrogate pair.
  while (prefix > 0 && isLowSurrogate(oldText.charCodeAt(prefix))) prefix -= 1;
  while (suffix > 0 && isHighSurrogate(oldText.charCodeAt(oldText.length - suffix - 1))) suffix -= 1;

  // Grow the changed span outward until it is non-empty and occurs exactly once in the
  // paragraph content, so a literal search finds this span and no other.
  let growLeft = true;
  for (;;) {
    const oldWindow = oldText.slice(prefix, oldText.length - suffix);
    if (oldWindow.length > MAX_WINDOW_LENGTH) return { kind: "whole" };
    if (oldWindow.length > 0 && occurrences(oldText, oldWindow) === 1) {
      return { kind: "window", oldWindow, newWindow: newText.slice(prefix, newText.length - suffix), prefixLength: prefix };
    }
    if (prefix === 0 && suffix === 0) return { kind: "whole" };
    if ((growLeft && prefix > 0) || suffix === 0) prefix -= 1;
    else suffix -= 1;
    growLeft = !growLeft;
  }
}

function isLowSurrogate(code: number): boolean { return code >= 0xdc00 && code <= 0xdfff; }
function isHighSurrogate(code: number): boolean { return code >= 0xd800 && code <= 0xdbff; }
