import { randomBytes } from "node:crypto";
import {
  constants,
  copyFileSync,
  existsSync,
  lstatSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  realpathSync,
  renameSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { basename, dirname, extname, join, relative, resolve } from "node:path";
import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import {
  type FinalizeOptions,
  type FinalizeResult,
  type OpLogJSON,
  Presentation,
  type Recording,
  type SlideSize,
  type ThemePreset,
  resolvePreset,
  withoutLocalFiles,
} from "@artiwright/presentation";
import {
  Workbook,
  type WorkbookFinalizeOptions,
  type WorkbookFinalizeResult,
  type WorkbookJSON,
} from "@artiwright/spreadsheet";
import { TokenError } from "@artiwright/tokens";
import { fromBinary, toBinary } from "@bufbuild/protobuf";

const SAFE = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/;

export interface OutputRecord {
  /** Path relative to the session folder. */
  path: string;
  sha256: string;
  bytes: number;
  /** Undo steps applied when it was published: the document's version. */
  version: number;
  at: string;
  receipt?: string;
  /** Where the finished file was also saved for the user (absolute), when finalize was given a folder. */
  published?: string;
}

/** Where finalize saves a finished file besides the session's own outputs. */
export interface PublishOptions {
  /** File name, e.g. "q3-review.pptx". With `folder`, also a path: relative to it, or absolute. */
  file?: string;
  /**
   * Saves the finished file into this folder too (the user's working folder): the session keeps
   * its own copy, with the manifest and receipt, and the user gets the file where they work.
   */
  folder?: string;
  /**
   * @internal The name in outputs/ that finalizeTarget chose, for a server that checks the file in
   * another process (its sandbox) and then saves it for the user with publishOutput.
   */
  sessionFile?: string;
}

type Published<R> = R & { published?: string };

/** Where a finished file goes (finalizeTarget), or why it can't go there. */
export type FinalizeTarget =
  | { file: string; publish?: string }
  | { blocked: FinalizeResult & WorkbookFinalizeResult };

export type DocumentKind = "presentation" | "workbook";

export interface DocumentInfo {
  name: string;
  kind: DocumentKind;
  /** Presentations: slides. */
  slides?: number;
  /** Workbooks: sheet names. */
  sheets?: string[];
  /** Steps applied (the version); canUndo / canRedo from the op log. */
  version: number;
  canUndo: boolean;
  canRedo: boolean;
  outputs: OutputRecord[];
  /** The document's theme: its name and the preset it came from, if any. */
  theme: { name: string; preset?: string };
}

function themeOf(t: { name: string; preset: string | undefined }): { name: string; preset?: string } {
  return t.preset ? { name: t.name, preset: t.preset } : { name: t.name };
}

/** A theme setting as text: the preset name, the defineTheme name, or the template path. */
export function describeSetting(theme: ThemeSetting): string {
  if (typeof theme === "string") return theme;
  if ("template" in theme)
    return typeof theme.template === "string" ? theme.template : "template (file content)";
  return theme.name;
}

export interface SessionStatus {
  id: string;
  createdAt: string;
  updatedAt: string;
  documents: DocumentInfo[];
  /** The theme the app set for new documents in this session (setTheme), if any. */
  theme?: string;
}

interface Meta {
  id: string;
  createdAt: string;
  updatedAt: string;
  outputs: Record<string, OutputRecord[]>;
  /** The session's theme for new documents, set by the app (setTheme). */
  theme?: ThemeSetting;
}

/**
 * A theme for new documents: a built-in preset name ("ledger"), a preset object (defineTheme), or
 * a company template, as a path to a .potx/.pptx/.xltx/.xlsx or as `{ template: bytes }`. A deck
 * starts from a deck template (its masters, layouts and theme); a workbook made while the theme
 * is a deck template takes the template's colors and fonts, and the other way round.
 */
export type ThemeSetting = string | ThemePreset | { template: string | Uint8Array };

/** Where a document's theme came from, as `artiwright_status` reports it. */
export interface ThemeInfo {
  name: string;
  source: "template" | "preset" | "default";
}

/** True when the setting names a template file rather than a preset. */
export function isTemplateSetting(theme: ThemeSetting): boolean {
  return typeof theme === "object" && "template" in theme
    ? true
    : typeof theme === "string" && /\.(potx|pptx|xltx|xlsx)$/i.test(theme);
}

/** Checks a setting early: a preset that exists, or a template file that can be read. */
export function checkThemeSetting(theme: ThemeSetting): void {
  if (typeof theme === "string" && !isTemplateSetting(theme)) {
    resolvePreset(theme);
    return;
  }
  if (typeof theme === "string" && !existsSync(theme))
    throw new TokenError(`Theme template "${theme}" does not exist.`, theme);
  if (typeof theme === "object" && !("template" in theme)) resolvePreset(theme);
}

function templateBytes(theme: ThemeSetting): Uint8Array {
  if (typeof theme === "string") return new Uint8Array(readFileSync(theme));
  if (typeof theme === "object" && "template" in theme)
    return typeof theme.template === "string" ? new Uint8Array(readFileSync(theme.template)) : theme.template;
  throw new TokenError("Not a template theme.", "theme");
}

/** Colors and fonts of a template file, as a preset for the other kind of document. */
async function presetFromTemplate(bytes: Uint8Array): Promise<ThemePreset> {
  const kind = packageKind(bytes);
  const doc = fromBinary(
    pb.DocumentSchema,
    kind === "workbook" ? await getEngine().readXlsx(bytes) : await getEngine().readPptx(bytes),
  );
  const theme =
    doc.body.case === "presentation" || doc.body.case === "workbook" ? doc.body.value.theme : undefined;
  const base = resolvePreset("classic");
  if (!theme) return base;
  const colors = { ...base.colors };
  for (const slot of Object.keys(colors) as Array<keyof typeof colors>) {
    const v = theme.colors?.[slot];
    if (v && /^[0-9A-Fa-f]{6}$/.test(v)) colors[slot] = v.toUpperCase();
  }
  return {
    ...base,
    name: theme.name || "Template",
    colors,
    fonts: {
      heading: theme.fonts?.majorLatin || base.fonts.heading,
      body: theme.fonts?.minorLatin || base.fonts.body,
    },
  };
}

/**
 * Sessions on disk, one folder each: a chat or agent run keeps its documents between turns (and
 * processes) as op logs, next to what it published. One writer per session at a time.
 *
 * ```
 * <root>/<session>/session.json            status and published outputs
 * <root>/<session>/documents/deck.ops.json the deck as a replayable op log
 * <root>/<session>/outputs/…               finalized files and manifests
 * <root>/<session>/previews/…              rendered PNGs
 * <root>/<session>/.artiwright/receipts/  finalize receipts
 * ```
 */
export class SessionStore {
  readonly root: string;
  private readonly open = new Map<string, Session>();

  /**
   * `trusted: true` takes `root` as an existing, already-resolved folder and leaves it alone; the
   * sandbox uses it, since a sandboxed process may only touch its own session folder.
   */
  constructor(options: { root: string; trusted?: boolean }) {
    if (options.trusted) {
      this.root = resolve(options.root);
      return;
    }
    mkdirSync(options.root, { recursive: true });
    this.root = realpathSync(resolve(options.root));
  }

  /** The session with this id, created on first use. Ids: letters, digits, "_", "-", "." (max 128). */
  session(id: string): Session {
    checkName(id, "session id");
    let session = this.open.get(id);
    if (!session) {
      session = new Session(id, join(this.root, id));
      this.open.set(id, session);
    }
    return session;
  }

  /** Ids of the sessions on disk. */
  list(): string[] {
    return readdirSync(this.root, { withFileTypes: true })
      .filter(
        (d) => d.isDirectory() && SAFE.test(d.name) && existsSync(join(this.root, d.name, "session.json")),
      )
      .map((d) => d.name)
      .sort();
  }
}

/** How many earlier states a workbook keeps for undo. */
const WORKBOOK_HISTORY = 30;

interface WorkbookHistoryJSON {
  format: "artiwright.workbook-history.v1";
  states: WorkbookJSON[];
  /** Index of the current state; states after it can be redone. */
  cursor: number;
}

/**
 * A workbook in a session, with its saved states for undo: change `doc.workbook`, then call
 * session.save(name) to record the change as one step.
 */
export class WorkbookDocument {
  constructor(
    public workbook: Workbook,
    private states: WorkbookJSON[],
    private cursor: number,
    /** The file the workbook was opened from and what was read from it, if it was. */
    private readonly file?: { source: Uint8Array; document: pb.Document },
  ) {}

  /** Steps since the workbook was created. */
  get version(): number {
    return this.cursor;
  }

  get canUndo(): boolean {
    return this.cursor > 0;
  }

  get canRedo(): boolean {
    return this.cursor < this.states.length - 1;
  }

  /** Back one step; false when there is nothing to undo. */
  undo(): boolean {
    if (!this.canUndo) return false;
    this.cursor--;
    this.workbook = WorkbookDocument.load(this.states[this.cursor] as WorkbookJSON, this.file);
    return true;
  }

  redo(): boolean {
    if (!this.canRedo) return false;
    this.cursor++;
    this.workbook = WorkbookDocument.load(this.states[this.cursor] as WorkbookJSON, this.file);
    return true;
  }

  /** @internal Records the current workbook as a new step (dropping anything that could be redone). */
  commit(): void {
    const json = this.workbook.toJSON();
    const last = this.states[this.cursor];
    if (last && JSON.stringify(last) === JSON.stringify(json)) return;
    this.states = [...this.states.slice(0, this.cursor + 1), json];
    const drop = Math.max(0, this.states.length - WORKBOOK_HISTORY);
    this.states = this.states.slice(drop);
    this.cursor = this.states.length - 1;
  }

  /** @internal */
  toJSON(): WorkbookHistoryJSON {
    return { format: "artiwright.workbook-history.v1", states: this.states, cursor: this.cursor };
  }

  /** @internal */
  static fromJSON(
    json: WorkbookHistoryJSON,
    file?: { source: Uint8Array; document: pb.Document },
  ): WorkbookDocument {
    const cursor = Math.min(json.cursor, json.states.length - 1);
    return new WorkbookDocument(
      WorkbookDocument.load(json.states[cursor] as WorkbookJSON, file),
      json.states,
      cursor,
      file,
    );
  }

  private static load(json: WorkbookJSON, file?: { source: Uint8Array; document: pb.Document }): Workbook {
    return file ? Workbook.fromJSONOpened(json, file) : Workbook.fromJSON(json);
  }

  /** @internal A workbook opened from a file, as its first state. */
  static opened(source: Uint8Array, document: pb.Document): WorkbookDocument {
    const wb = Workbook.fromModel(source, document);
    return new WorkbookDocument(wb, [wb.toJSON()], 0, { source, document });
  }

  /** @internal A new workbook with one empty sheet, as its first state. */
  static create(theme?: string | ThemePreset): WorkbookDocument {
    const wb = Workbook.create(theme === undefined ? {} : { theme });
    wb.sheets.add("Sheet1");
    return new WorkbookDocument(wb, [wb.toJSON()], 0);
  }
}

export class Session {
  private readonly docs = new Map<string, Recording>();
  private readonly books = new Map<string, WorkbookDocument>();
  /** The on-disk version each loaded document came from (see refresh). */
  private readonly stamps = new Map<string, string>();
  private queue: Promise<unknown> = Promise.resolve();
  private metaData: Meta;
  /** The version of session.json metaData was read from or written as (see refresh). */
  private metaStamp: string | undefined;

  /** @internal Use store.session(id). */
  constructor(
    readonly id: string,
    readonly dir: string,
  ) {
    mkdirSync(join(dir, "documents"), { recursive: true });
    const file = join(dir, "session.json");
    const now = new Date().toISOString();
    this.metaData = existsSync(file)
      ? (JSON.parse(readFileSync(file, "utf8")) as Meta)
      : { id, createdAt: now, updatedAt: now, outputs: {} };
    this.metaStamp = stamp(file);
    if (!existsSync(file)) this.writeMeta();
  }

  /**
   * The session's status and outputs, as last written by any process: the sandbox records the
   * files it finalizes, the server the theme, so each reads the other's writes before its own.
   */
  private get meta(): Meta {
    const file = join(this.dir, "session.json");
    const now = stamp(file);
    if (now && now !== this.metaStamp) {
      try {
        this.metaData = JSON.parse(readFileSync(file, "utf8")) as Meta;
        this.metaStamp = now;
      } catch {
        // Unreadable: keep what was read before.
      }
    }
    return this.metaData;
  }

  private set meta(value: Meta) {
    this.metaData = value;
  }

  /**
   * Runs `fn` alone: calls on one session never interleave, so two agent turns can't write the
   * same op log at once. Everything that changes the session goes through here.
   */
  exclusive<T>(fn: () => Promise<T> | T): Promise<T> {
    const run = this.queue.then(fn, fn);
    this.queue = run.catch(() => undefined);
    return run;
  }

  /**
   * The theme the app set for this session's new documents (setTheme), if any. A template comes
   * from the session's own copy, never from the path in session.json: code in the sandbox can
   * write that file, and the path would let it make the server read any file.
   */
  get theme(): ThemeSetting | undefined {
    const theme = this.meta.theme;
    if (theme === undefined || !isTemplateSetting(theme)) return theme;
    const copy = this.themeCopyPath();
    if (!existsSync(copy) || lstatSync(copy).isSymbolicLink())
      throw new TokenError(
        `Session "${this.id}" has no copy of its theme template; set the theme again (setTheme).`,
        "theme",
      );
    return { template: new Uint8Array(readFileSync(copy)) };
  }

  private themeCopyPath(): string {
    return join(this.dir, ".artiwright", "theme-template");
  }

  /**
   * Sets the theme for documents this session creates from now on: a preset name, a defineTheme
   * object, or a template path. Documents that exist keep theirs. `undefined` clears it.
   */
  setTheme(theme: ThemeSetting | undefined): void {
    if (theme !== undefined) {
      checkThemeSetting(theme);
      if (typeof theme === "object" && "template" in theme && typeof theme.template !== "string")
        throw new TokenError(
          "A session theme template must be a file path (it is stored in session.json).",
          "theme",
        );
    }
    if (theme !== undefined && isTemplateSetting(theme)) {
      // Kept as a copy in the session (see the theme getter); session.json keeps the path to show.
      mkdirSync(dirname(this.themeCopyPath()), { recursive: true });
      writeFileSync(this.themeCopyPath(), templateBytes(theme));
    }
    // Rebuilt rather than deleted from, so session.json has no theme key when none is set.
    const { theme: _old, ...rest } = this.meta;
    this.meta = theme === undefined ? rest : { ...rest, theme };
    this.writeMeta();
  }

  /**
   * Creates a new document in a theme and saves it: a deck from a deck template keeps the
   * template's masters and layouts (without its slides), a workbook from a workbook template is
   * that template; across kinds the template's colors and fonts are used; a preset is applied as is.
   */
  async createDocument(
    name: string,
    kind: "presentation" | "workbook",
    theme: ThemeSetting | undefined,
    options: { size?: SlideSize } = {},
  ): Promise<ThemeInfo> {
    checkName(name, "document name");
    if (this.has(name)) throw new TokenError(`Session "${this.id}" already has a document "${name}".`, name);
    if (theme !== undefined) checkThemeSetting(theme);
    if (theme !== undefined && isTemplateSetting(theme)) {
      const bytes = templateBytes(theme);
      const fileKind = packageKind(bytes) === "workbook" ? "workbook" : "presentation";
      if (fileKind === kind) {
        const doc = await this.importFile(name, bytes, { template: true });
        const t = "deck" in doc ? doc.deck.theme : doc.workbook.theme;
        return { name: t.name, source: "template" };
      }
      const preset = await presetFromTemplate(bytes);
      return this.createDocument(name, kind, preset, options);
    }
    // Templates were handled above, so what is left is a preset name or object.
    const preset =
      theme === undefined
        ? undefined
        : typeof theme === "string"
          ? theme.toLowerCase()
          : (theme as ThemePreset);
    if (kind === "workbook") {
      const doc = WorkbookDocument.create(preset);
      this.books.set(name, doc);
      writeAtomic(this.bookPath(name), `${JSON.stringify(doc.toJSON())}\n`);
      this.remember(name);
      this.touch();
      return { name: doc.workbook.theme.name, source: preset === undefined ? "default" : "preset" };
    }
    const rec = Presentation.record({
      ...(options.size ? { size: options.size } : {}),
      ...(preset ? { theme: preset } : {}),
    });
    this.docs.set(name, rec);
    this.save(name);
    return { name: rec.deck.theme.name, source: preset === undefined ? "default" : "preset" };
  }

  /** Whether the session has a document with this name. */
  has(name: string): boolean {
    checkName(name, "document name");
    return (
      this.docs.has(name) ||
      this.books.has(name) ||
      existsSync(this.logPath(name)) ||
      existsSync(this.bookPath(name))
    );
  }

  /** What a document is, or undefined when the session has none by that name. */
  kind(name: string): DocumentKind | undefined {
    checkName(name, "document name");
    if (this.books.has(name) || existsSync(this.bookPath(name))) return "workbook";
    if (this.docs.has(name) || existsSync(this.logPath(name))) return "presentation";
    return undefined;
  }

  /**
   * A workbook document: loaded from its saved states, or created (`{ create: true }`) with one
   * empty sheet. Change `doc.workbook`, then call save().
   */
  workbook(name = "workbook", options: { create?: boolean } = {}): WorkbookDocument {
    checkName(name, "document name");
    const cached = this.books.get(name);
    if (cached) return cached;
    if (this.docs.has(name) || existsSync(this.logPath(name))) {
      throw new TokenError(
        `"${name}" is a presentation, not a workbook. Use another name for the workbook.`,
        name,
      );
    }
    let doc: WorkbookDocument;
    if (existsSync(this.bookPath(name))) {
      // A workbook opened from a file keeps that file and what was read from it beside its states.
      const source = this.sourcePath(name, "xlsx");
      const file = existsSync(source)
        ? {
            source: new Uint8Array(readFileSync(source)),
            document: fromBinary(pb.DocumentSchema, readFileSync(this.modelPath(name))),
          }
        : undefined;
      doc = WorkbookDocument.fromJSON(
        JSON.parse(readFileSync(this.bookPath(name), "utf8")) as WorkbookHistoryJSON,
        file,
      );
    } else if (options.create) {
      doc = WorkbookDocument.create();
    } else {
      throw new TokenError(`Session "${this.id}" has no workbook "${name}".`, name, this.names());
    }
    this.books.set(name, doc);
    this.remember(name);
    return doc;
  }

  /**
   * The document's recording: replayed from its op log, or created (`{ create: true }`) when new.
   * Change it through `recording.deck`, then call save().
   */
  document(name = "deck", options: { create?: boolean; size?: SlideSize } = {}): Recording {
    checkName(name, "document name");
    const cached = this.docs.get(name);
    if (cached) return cached;
    if (this.books.has(name) || existsSync(this.bookPath(name))) {
      throw new TokenError(
        `"${name}" is a workbook, not a presentation. Use another name for the deck.`,
        name,
      );
    }
    let rec: Recording;
    if (existsSync(this.logPath(name))) {
      const json = JSON.parse(readFileSync(this.logPath(name), "utf8")) as OpLogJSON;
      // A deck opened from a file replays on top of it.
      const opened = existsSync(this.sourcePath(name, "pptx"))
        ? (() => {
            const doc = fromBinary(pb.DocumentSchema, readFileSync(this.modelPath(name)));
            if (doc.body.case !== "presentation")
              throw new TokenError(`The model of "${name}" is not a deck.`, name);
            return {
              model: doc.body.value,
              source: new Uint8Array(readFileSync(this.sourcePath(name, "pptx"))),
            };
          })()
        : undefined;
      // A log keeps images as bytes, so replaying reads no image file: the sandbox writes the log,
      // and a path in it must not make the server read a file.
      rec = withoutLocalFiles(() =>
        opened ? Presentation.resumeOpened(json, opened) : Presentation.resume(json),
      );
    } else if (options.create) {
      rec = Presentation.record(options.size ? { size: options.size } : {});
    } else {
      throw new TokenError(
        `Session "${this.id}" has no document "${name}". ${this.names().length ? `It has: ${this.names().join(", ")}.` : "Create one with { create: true }."}`,
        name,
        this.names(),
      );
    }
    this.docs.set(name, rec);
    this.remember(name);
    return rec;
  }

  /**
   * Opens an existing file into the session as document `name`: a .pptx or .potx becomes a deck,
   * an .xlsx or .xltx a workbook. The file and what was read from it are kept next to the
   * document, and changes are recorded on top. With `template`, a deck starts without the file's
   * slides (its theme, masters and layouts stay); a workbook template is filled in as it is.
   * Finalizing writes the edits into a copy of the file; the file itself is never changed.
   */
  async importFile(
    name: string,
    bytes: Uint8Array,
    options: { template?: boolean } = {},
  ): Promise<Recording | WorkbookDocument> {
    checkName(name, "document name");
    if (this.has(name)) {
      throw new TokenError(`Session "${this.id}" already has a document "${name}". Pick another name.`, name);
    }
    if (packageKind(bytes) === "workbook") {
      const doc = fromBinary(pb.DocumentSchema, await getEngine().readXlsx(bytes));
      if (doc.body.case !== "workbook") throw new TokenError("That file is not a workbook.", name);
      writeAtomic(this.sourcePath(name, "xlsx"), bytes);
      writeAtomic(this.modelPath(name), toBinary(pb.DocumentSchema, doc));
      const book = WorkbookDocument.opened(bytes, doc);
      this.books.set(name, book);
      writeAtomic(this.bookPath(name), `${JSON.stringify(book.toJSON())}\n`);
      this.remember(name);
      this.touch();
      return book;
    }
    const doc = fromBinary(pb.DocumentSchema, await getEngine().readPptx(bytes));
    if (doc.body.case !== "presentation") throw new TokenError("That file is not a presentation.", name);
    writeAtomic(this.sourcePath(name, "pptx"), bytes);
    writeAtomic(this.modelPath(name), toBinary(pb.DocumentSchema, doc));
    const rec = Presentation.recordOpened(doc.body.value, bytes);
    if (options.template) {
      rec.group(() => {
        for (const slide of [...rec.deck.slides.items]) rec.deck.slides.remove(slide.id);
      });
    }
    this.docs.set(name, rec);
    this.save(name);
    return rec;
  }

  /** Writes a document's op log (atomically: a temporary file, then a rename). */
  save(name = "deck"): void {
    const book = this.books.get(name);
    if (book) {
      book.commit();
      writeAtomic(this.bookPath(name), `${JSON.stringify(book.toJSON())}\n`);
      this.remember(name);
      this.touch();
      return;
    }
    const rec = this.docs.get(name);
    if (!rec) return;
    writeAtomic(this.logPath(name), `${JSON.stringify(rec.toJSON())}\n`);
    this.remember(name);
    this.touch();
  }

  /** Forgets unsaved changes: the next document() call replays the saved op log. */
  discard(name = "deck"): void {
    this.docs.delete(name);
    this.books.delete(name);
    this.stamps.delete(name);
  }

  /**
   * Keeps the loaded document if its file is unchanged since it was loaded or saved, else forgets
   * it, so another process's writes (the sandbox's) are read and a long session isn't replayed from
   * its op log on every call. Saves are atomic renames, so a new inode marks every write.
   */
  refresh(name = "deck"): void {
    if (!this.docs.has(name) && !this.books.has(name)) return;
    if (this.stampOf(name) !== this.stamps.get(name)) this.discard(name);
  }

  private remember(name: string): void {
    const stamp = this.stampOf(name);
    if (stamp) this.stamps.set(name, stamp);
    else this.stamps.delete(name);
  }

  private stampOf(name: string): string | undefined {
    return stamp(this.bookPath(name)) ?? stamp(this.logPath(name));
  }

  /** Writes a workbook's undo/redo position without recording a new step. */
  saveWorkbookPosition(name: string): void {
    const book = this.books.get(name);
    if (!book) return;
    writeAtomic(this.bookPath(name), `${JSON.stringify(book.toJSON())}\n`);
    this.remember(name);
    this.touch();
  }

  /** Renders a workbook's sheets (by name; all by default) into previews/. */
  async sheetPreviews(name = "workbook", sheets?: string[], range?: string): Promise<string[]> {
    const wb = this.workbook(name).workbook;
    const list = sheets?.length ? sheets : wb.sheets.items.map((s) => s.name);
    const dir = join(this.dir, "previews", name);
    mkdirSync(dir, { recursive: true });
    const out: string[] = [];
    for (const sheetName of list) {
      const sheet = wb.sheets.get(sheetName);
      if (!sheet)
        throw new TokenError(
          `No sheet "${sheetName}". Sheets: ${wb.sheets.items.map((s) => s.name).join(", ")}.`,
          sheetName,
        );
      const png = await sheet.render(range ? { range } : {});
      const file = join(dir, `${sheet.name.replace(/[^A-Za-z0-9_.-]+/g, "_")}.png`);
      writeAtomic(file, png);
      out.push(file);
    }
    return out;
  }

  /**
   * Finalizes a workbook into outputs/ (default file: <name>-v<version>.xlsx), and into `folder`
   * when given.
   */
  async finalizeWorkbook(
    name = "workbook",
    options: Omit<WorkbookFinalizeOptions, "root" | "output"> & PublishOptions = {},
  ): Promise<Published<WorkbookFinalizeResult>> {
    const doc = this.workbook(name);
    const { file: _file, folder, sessionFile, ...rest } = options;
    const target = sessionFile
      ? { file: sessionFile }
      : this.target(options.file ?? `${name}-v${doc.version}.xlsx`, ".xlsx", folder);
    if ("blocked" in target) return target.blocked;
    const result = await doc.workbook.finalize({
      ...rest,
      root: this.dir,
      output: join("outputs", target.file),
    });
    return this.published(name, doc.version, result, target.publish);
  }

  /** Renders a document's slides (1-based numbers; all by default) into previews/. */
  async previews(name = "deck", slides?: number[]): Promise<string[]> {
    const deck = this.document(name).deck;
    const numbers = slides ?? deck.slides.items.map((_, i) => i + 1);
    const images = await deck.render({ slides: numbers });
    const dir = join(this.dir, "previews", name);
    mkdirSync(dir, { recursive: true });
    return images.map((png, i) => {
      const file = join(dir, `slide-${String(numbers[i]).padStart(2, "0")}.png`);
      writeAtomic(file, png);
      return file;
    });
  }

  /**
   * Finalizes a document into outputs/ (default file: <name>-v<version>.pptx) inside the session,
   * and into `folder` when given, and records the result. The receipt goes to the session's
   * .artiwright/receipts.
   */
  async finalize(
    name = "deck",
    options: Omit<FinalizeOptions, "root" | "output"> & PublishOptions = {},
  ): Promise<Published<FinalizeResult>> {
    const rec = this.document(name);
    const version = versionOf(rec);
    const { file: _file, folder, sessionFile, ...rest } = options;
    const target = sessionFile
      ? { file: sessionFile }
      : this.target(options.file ?? `${name}-v${version}.pptx`, ".pptx", folder);
    if ("blocked" in target) return target.blocked;
    // The deck's numbers should come from the session's workbooks, when it has any.
    const grids = this.names()
      .filter((n) => this.kind(n) === "workbook")
      .flatMap((n) =>
        this.workbook(n).workbook.sheets.items.map((sheet) => {
          const used = sheet.usedRange;
          return used ? (sheet.range(used.address).values as unknown[][]) : [];
        }),
      );
    const result = await rec.deck.finalize({
      ...rest,
      root: this.dir,
      output: join("outputs", target.file),
      ...(grids.length ? { numbers: { grids } } : {}),
    });
    return this.published(name, version, result, target.publish);
  }

  /**
   * @internal Where finalizing a document would put the file, as finalize works it out: its name in
   * outputs/ and, with a folder, the user's path. With sessionFile and publishOutput, a server
   * checks the file in its sandbox, which can't see the user's folder, and saves it there itself.
   */
  finalizeTarget(name: string, options: { file?: string; folder?: string } = {}): FinalizeTarget {
    if (this.kind(name) === "workbook")
      return this.target(
        options.file ?? `${name}-v${this.workbook(name).version}.xlsx`,
        ".xlsx",
        options.folder,
      );
    return this.target(
      options.file ?? `${name}-v${versionOf(this.document(name))}.pptx`,
      ".pptx",
      options.folder,
    );
  }

  /**
   * @internal Saves a file finalized with sessionFile to the user's path (see finalizeTarget), as
   * finalize does with a folder: never over an existing file. A file that can't be saved there
   * blocks, and the session forgets it was published.
   */
  publishOutput<R extends FinalizeResult | WorkbookFinalizeResult>(
    name: string,
    result: R,
    publish: string,
  ): Published<R> {
    if (!result.ok || !result.path || result.sha256 === undefined) return result;
    const path = relative(this.dir, result.path);
    const blocked = this.copyOut(result, publish);
    const records = this.meta.outputs[name] ?? [];
    if (blocked) this.meta.outputs[name] = records.filter((r) => r.path !== path);
    else this.meta.outputs[name] = records.map((r) => (r.path === path ? { ...r, published: publish } : r));
    this.touch();
    return blocked ?? ({ ...result, path: publish, published: publish } as Published<R>);
  }

  /**
   * Where a finished file goes: its name in outputs/ and, with a folder, the user's path. In the
   * user's folder nothing is overwritten; the session's own copy just takes a free name.
   */
  private target(file: string, ext: ".pptx" | ".xlsx", folder: string | undefined): FinalizeTarget {
    if (folder === undefined) {
      checkName(file.replace(/\.(pptx|xlsx)$/i, ""), "output file name");
      return { file };
    }
    const publish = resolve(folder, file);
    const blocked = (code: string, message: string) => ({
      blocked: {
        ok: false,
        blocking: [{ step: 1, code, message }],
        warnings: [],
        checks: [{ step: 1, code, ok: false }],
      },
    });
    if (extname(publish).toLowerCase() !== ext)
      return blocked(`path/not-${ext.slice(1)}`, `The file must end in ${ext}.`);
    if (existsSync(publish))
      return blocked(
        "path/exists",
        `${publish} already exists; finalize never overwrites. Save this version as ${freeName(publish)}.`,
      );
    // The session's copy: the same name, made safe, and free in outputs/.
    const stem =
      basename(publish, extname(publish))
        .replace(/[^A-Za-z0-9_.-]+/g, "-")
        .replace(/^[^A-Za-z0-9]+/, "")
        .slice(0, 100) || "document";
    return { file: freeName(join(this.dir, "outputs", `${stem}${ext}`)), publish };
  }

  /** Records a finalized file, after saving it to the user's path when there is one. */
  private published<R extends FinalizeResult | WorkbookFinalizeResult>(
    name: string,
    version: number,
    result: R,
    publish: string | undefined,
  ): Published<R> {
    if (!result.ok || !result.path || result.sha256 === undefined) return result;
    if (publish) {
      const blocked = this.copyOut(result, publish);
      if (blocked) return blocked;
    }
    const record: OutputRecord = {
      path: relative(this.dir, result.path),
      sha256: result.sha256,
      bytes: result.bytes ?? 0,
      version,
      at: new Date().toISOString(),
      ...(result.receiptPath ? { receipt: relative(this.dir, result.receiptPath) } : {}),
      ...(publish ? { published: publish } : {}),
    };
    this.meta.outputs[name] = [...(this.meta.outputs[name] ?? []), record];
    this.touch();
    return publish ? ({ ...result, path: publish, published: publish } as Published<R>) : result;
  }

  /** Copies a checked file to the user's path, never over a file; the blocked result if it can't. */
  private copyOut<R extends FinalizeResult | WorkbookFinalizeResult>(
    result: R,
    publish: string,
  ): Published<R> | undefined {
    try {
      mkdirSync(dirname(publish), { recursive: true });
      copyFileSync(result.path as string, publish, constants.COPYFILE_EXCL);
      return undefined;
    } catch (e) {
      const message = `Checked, but could not save it to ${publish}: ${(e as Error).message}. The checked file is at ${result.path}.`;
      return {
        ...result,
        ok: false,
        blocking: [{ step: 8, code: "publish/not-saved", message }],
      } as Published<R>;
    }
  }

  /** What the session holds: documents with their slide counts, versions and published outputs. */
  status(): SessionStatus {
    return {
      id: this.id,
      createdAt: this.meta.createdAt,
      updatedAt: this.meta.updatedAt,
      documents: this.names().map((name) => {
        if (this.kind(name) === "workbook") {
          const doc = this.workbook(name);
          return {
            name,
            kind: "workbook" as const,
            sheets: doc.workbook.sheets.items.map((s) => s.name),
            version: doc.version,
            canUndo: doc.canUndo,
            canRedo: doc.canRedo,
            outputs: this.meta.outputs[name] ?? [],
            theme: themeOf(doc.workbook.theme),
          };
        }
        const rec = this.document(name);
        return {
          name,
          kind: "presentation" as const,
          slides: rec.deck.slides.items.length,
          version: versionOf(rec),
          canUndo: rec.canUndo,
          canRedo: rec.canRedo,
          outputs: this.meta.outputs[name] ?? [],
          theme: themeOf(rec.deck.theme),
        };
      }),
      ...(this.meta.theme !== undefined ? { theme: describeSetting(this.meta.theme) } : {}),
    };
  }

  /** Document names, saved or in memory. */
  names(): string[] {
    const files = readdirSync(join(this.dir, "documents"));
    const saved = [
      ...files.filter((f) => f.endsWith(".ops.json")).map((f) => f.slice(0, -".ops.json".length)),
      ...files.filter((f) => f.endsWith(".workbook.json")).map((f) => f.slice(0, -".workbook.json".length)),
    ];
    return [...new Set([...saved, ...this.docs.keys(), ...this.books.keys()])].sort();
  }

  private bookPath(name: string): string {
    return join(this.dir, "documents", `${name}.workbook.json`);
  }

  private logPath(name: string): string {
    return join(this.dir, "documents", `${name}.ops.json`);
  }

  /** The file a deck or workbook was opened from. */
  private sourcePath(name: string, extension: "pptx" | "xlsx"): string {
    return join(this.dir, "documents", `${name}.source.${extension}`);
  }

  /** What the engine read from that file (so replaying needs no engine call). */
  private modelPath(name: string): string {
    return join(this.dir, "documents", `${name}.model.pb`);
  }

  private touch(): void {
    this.meta.updatedAt = new Date().toISOString();
    this.writeMeta();
  }

  private writeMeta(): void {
    const file = join(this.dir, "session.json");
    writeAtomic(file, `${JSON.stringify(this.metaData, null, 2)}\n`);
    this.metaStamp = stamp(file);
  }
}

/** Whether a package is a workbook or a deck, from its part names (in the zip's directory). */
export function packageKind(bytes: Uint8Array): DocumentKind {
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).includes("xl/workbook.xml")
    ? "workbook"
    : "presentation";
}

/** The document's version: undo steps applied (creating the deck is not one). */
function versionOf(rec: Recording): number {
  return (rec.toJSON().cursor ?? 1) - 1;
}

function checkName(value: string, what: string): void {
  if (typeof value !== "string" || !SAFE.test(value) || value.includes(".."))
    throw new TokenError(
      `Invalid ${what} "${String(value)}": use letters, digits, "_", "-" or "." (max 128).`,
      String(value),
    );
}

/** A file's version: saves are atomic renames, so a new inode marks every write. */
function stamp(path: string): string | undefined {
  try {
    const st = statSync(path);
    return `${st.ino}:${st.mtimeMs}:${st.size}`;
  } catch {
    return undefined;
  }
}

function writeAtomic(path: string, data: string | Uint8Array): void {
  const tmp = `${path}.${randomBytes(4).toString("hex")}.tmp`;
  writeFileSync(tmp, data);
  renameSync(tmp, path);
}

/** A file name for `path` that isn't taken in its folder: its own, else "<stem>-v2", "-v3" … */
function freeName(path: string): string {
  if (!existsSync(path)) return basename(path);
  const ext = extname(path);
  const stem = basename(path, ext).replace(/-v\d+$/, "");
  for (let v = 2; ; v++) {
    const name = `${stem}-v${v}${ext}`;
    if (!existsSync(join(dirname(path), name))) return name;
  }
}
