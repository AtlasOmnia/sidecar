// SPDX-License-Identifier: Apache-2.0
// A small in-memory Word document for selection-edit tests. It models only what these tests
// need, following the native Word for Mac behaviour recorded in AtlasOmnia/sidecar#1 and #2:
// - paragraph properties (style, list membership) live on the paragraph mark;
// - Range.insertText(text, "Replace") keeps a selected trailing paragraph mark, deletes inner
//   marks (the merged paragraph keeps the following mark's style), gives every inserted
//   character the formatting of the first replaced character, and new marks copy the style of
//   the paragraph they are inserted into;
// - ranges track edits the way Office.js tracked range proxies do.
// It is a test double, not a claim about every Word host.

type Char = { ch: string; bold: boolean; italic: boolean; highlight?: string; style?: string; list?: boolean };
export type Run = { text: string; bold?: boolean; italic?: boolean };
export type ParagraphSpec = { runs: Run[] | string; style?: string; list?: boolean };

export class FakeWordDocument {
  chars: Char[] = [];
  private ranges = new Set<FakeRange>();
  selection!: FakeRange;
  /** Make the Nth context.sync() call reject (1-based); 0 = never. */
  failOnSync = 0;
  syncCount = 0;
  /** Optional hook to simulate a host that misbehaves on write. */
  afterReplace?: (doc: FakeWordDocument, at: number) => void;

  constructor(paragraphs: ParagraphSpec[]) {
    for (const p of paragraphs) {
      const runs = typeof p.runs === "string" ? [{ text: p.runs }] : p.runs;
      for (const run of runs) for (const ch of run.text) this.chars.push({ ch, bold: !!run.bold, italic: !!run.italic });
      this.chars.push({ ch: "\r", bold: false, italic: false, style: p.style ?? "Normal", list: !!p.list });
    }
    this.selection = this.track(0, 0);
  }

  get text(): string { return this.chars.map((c) => c.ch).join(""); }

  track(start: number, end: number): FakeRange {
    const range = new FakeRange(this, start, end);
    this.ranges.add(range);
    return range;
  }

  /** Select the first occurrence of `text` (which may include "\r"). */
  select(text: string): FakeRange {
    const at = this.text.indexOf(text);
    if (at < 0) throw new Error(`fixture text not found: ${JSON.stringify(text)}`);
    this.selection = this.track(at, at + text.length);
    return this.selection;
  }

  paragraphMarks(): number[] {
    const marks: number[] = [];
    this.chars.forEach((c, i) => { if (c.ch === "\r") marks.push(i); });
    return marks;
  }

  paragraphs(): FakeParagraph[] { return this.paragraphMarks().map((i) => new FakeParagraph(this, this.chars[i])); }

  /** Paragraph texts (without marks), styles and list numbering as a user would see them. */
  describe(): Array<{ text: string; style: string; number?: number }> {
    let number = 0;
    return this.paragraphs().map((p) => {
      number = p.mark.list ? number + 1 : 0;
      return { text: p.text, style: p.style, ...(p.mark.list ? { number } : {}) };
    });
  }

  /** Formatting of each character of the first occurrence of `text`. */
  formatOf(text: string): Array<{ ch: string; bold: boolean; italic: boolean; highlight?: string }> {
    const at = this.text.indexOf(text);
    if (at < 0) throw new Error(`text not found: ${JSON.stringify(text)}`);
    return this.chars.slice(at, at + text.length).map(({ ch, bold, italic, highlight }) => ({ ch, bold, italic, highlight }));
  }

  replace(start: number, end: number, text: string): [number, number] {
    let deleteEnd = end;
    if (end > start && this.chars[end - 1].ch === "\r") deleteEnd = end - 1; // Word keeps a selected trailing mark
    const source = this.chars[start < deleteEnd ? start : Math.max(0, start - 1)] ?? { bold: false, italic: false };
    this.chars.splice(start, deleteEnd - start);
    const containing = this.chars.slice(start).find((c) => c.ch === "\r")!;
    const inserted: Char[] = [...text].map((ch) => ch === "\r" || ch === "\n"
      ? { ch: "\r", bold: false, italic: false, style: containing.style, list: containing.list }
      : { ch, bold: source.ch === "\r" ? false : source.bold, italic: source.ch === "\r" ? false : source.italic });
    this.chars.splice(start, 0, ...inserted);
    const delta = inserted.length - (deleteEnd - start);
    for (const r of this.ranges) {
      if (r.end <= start && !(r.start === start && r.end === start)) continue;
      if (r.start >= deleteEnd) { r.start += delta; r.end += delta; continue; }
      r.start = Math.min(r.start, start);
      r.end = r.end >= deleteEnd ? r.end + delta : start + inserted.length;
    }
    this.afterReplace?.(this, start);
    return [start, start + inserted.length];
  }

  context(): Word.RequestContext {
    const doc = this;
    return {
      document: {
        getSelection: () => doc.selection,
        body: { get paragraphs() { return collection(doc.paragraphs()); } }
      },
      sync: async () => {
        doc.syncCount += 1;
        if (doc.syncCount === doc.failOnSync) throw new Error("simulated host failure");
      }
    } as unknown as Word.RequestContext;
  }
}

function collection<T>(items: T[]) { return { items, load: () => undefined }; }

export class FakeRange {
  isNullObject = false;
  constructor(private doc: FakeWordDocument, public start: number, public end: number) {}
  load(): void {}
  get text(): string { return this.doc.chars.slice(this.start, this.end).map((c) => c.ch).join(""); }
  get paragraphs() {
    const marks = this.doc.paragraphMarks();
    const items: FakeParagraph[] = [];
    let paragraphStart = 0;
    for (const mark of marks) {
      const paragraphEnd = mark + 1;
      const overlaps = this.start === this.end
        ? this.start >= paragraphStart && this.start < paragraphEnd
        : this.start < paragraphEnd && paragraphStart < this.end;
      if (overlaps) items.push(new FakeParagraph(this.doc, this.doc.chars[mark]));
      paragraphStart = paragraphEnd;
    }
    return collection(items);
  }
  get font() {
    const doc = this.doc;
    const range = this;
    return {
      set highlightColor(value: string) { for (let i = range.start; i < range.end; i++) doc.chars[i].highlight = value; }
    };
  }
  insertText(text: string, location: string): FakeRange {
    if (location !== "Replace") throw new Error(`fake supports Replace only, got ${location}`);
    const [start, end] = this.doc.replace(this.start, this.end, text);
    return this.doc.track(start, end);
  }
  delete(): void { this.doc.replace(this.start, this.end, ""); }
  intersectWithOrNullObject(other: FakeRange): FakeRange {
    const start = Math.max(this.start, other.start);
    const end = Math.min(this.end, other.end);
    if (start < end || (start === end && (this.start === this.end || other.start === other.end) && start >= this.start && start <= this.end)) {
      return this.doc.track(start, end);
    }
    const nothing = this.doc.track(0, 0);
    nothing.isNullObject = true;
    return nothing;
  }
  search(query: string, options: { matchCase?: boolean; matchWildcards?: boolean }) {
    if (options.matchWildcards) throw new Error("fake search is literal only");
    const needle = query.replace(/\^\^/g, "^");
    const hay = this.text;
    const items: FakeRange[] = [];
    const cmp = options.matchCase ? hay : hay.toLowerCase();
    const n = options.matchCase ? needle : needle.toLowerCase();
    for (let at = cmp.indexOf(n); at !== -1 && n.length > 0; at = cmp.indexOf(n, at + 1)) {
      items.push(this.doc.track(this.start + at, this.start + at + needle.length));
    }
    return collection(items);
  }
}

export class FakeParagraph {
  constructor(private doc: FakeWordDocument, readonly mark: Char) {}
  load(): void {}
  private bounds(): [number, number] {
    const markAt = this.doc.chars.indexOf(this.mark);
    if (markAt < 0) throw new Error("paragraph no longer exists");
    let start = markAt;
    while (start > 0 && this.doc.chars[start - 1].ch !== "\r") start -= 1;
    return [start, markAt];
  }
  get text(): string { const [s, m] = this.bounds(); return this.doc.chars.slice(s, m).map((c) => c.ch).join(""); }
  get style(): string { return this.mark.style ?? "Normal"; }
  set style(value: string) { this.mark.style = value; }
  getRange(location: string): FakeRange {
    const [s, m] = this.bounds();
    if (location === "Content") return this.doc.track(s, m);
    if (location === "Whole") return this.doc.track(s, m + 1);
    throw new Error(`fake getRange supports Content/Whole only, got ${location}`);
  }
}
