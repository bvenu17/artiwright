import { Markdown } from "@/components/Markdown";
import { Alert } from "@/components/ui/alert";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Sheet, SheetContent, SheetDescription, SheetTitle } from "@/components/ui/sheet";
import { Skeleton } from "@/components/ui/skeleton";
import { getDataText } from "@/lib/api";
import { parseCsv, toTable } from "@/lib/csv";
import { isNumeric } from "@/lib/format";
import type { Dataset, NoteDataset, TableDataset } from "@/lib/types";
import { cn } from "@/lib/utils";
import { ChevronRightIcon, FileTextIcon, RotateCwIcon, TableIcon } from "lucide-react";
import { type ReactNode, useCallback, useEffect, useMemo, useRef, useState } from "react";

const MAX_ROWS = 300;
const PLACEHOLDER_ROWS = [1, 2, 3, 4, 5, 6, 7, 8];

interface DataSheetProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  datasets: Dataset[] | null;
  error: string | null;
  onRetry: () => void;
}

/** The data the agents read: the CSV exports and the notes, each opening in full. */
export function DataSheet({ open, onOpenChange, datasets, error, onRetry }: DataSheetProps) {
  const [selected, setSelected] = useState<Dataset | null>(null);
  const tables = datasets?.filter((d): d is TableDataset => d.kind === "table") ?? [];
  const notes = datasets?.filter((d): d is NoteDataset => d.kind === "note") ?? [];

  return (
    <>
      <Sheet open={open} onOpenChange={onOpenChange}>
        <SheetContent side="right" aria-describedby="data-sheet-description">
          <div className="border-b px-5 py-4 pr-12">
            <SheetTitle>Data</SheetTitle>
            <SheetDescription id="data-sheet-description" className="mt-1">
              What the agents read. It's sample data for a made-up company, Brightline.
            </SheetDescription>
          </div>
          <div className="flex-1 space-y-6 overflow-y-auto px-5 py-5">
            {error ? (
              <Alert variant="destructive">
                <span className="flex-1">{error}</span>
                <Button size="sm" variant="outline" onClick={onRetry}>
                  <RotateCwIcon />
                  Retry
                </Button>
              </Alert>
            ) : !datasets ? (
              <div className="space-y-3">
                {[0, 1, 2].map((i) => (
                  <Skeleton key={i} className="h-32 rounded-xl" />
                ))}
              </div>
            ) : (
              <>
                <Section title="Tables" count={tables.length} hint="CSV exports from finance, the CRM and HR">
                  {tables.map((t) => (
                    <TableCard key={t.name} table={t} onOpen={() => setSelected(t)} />
                  ))}
                </Section>
                <Section title="Notes" count={notes.length} hint="Board update, plans and call notes">
                  {notes.map((n) => (
                    <NoteCard key={n.name} note={n} onOpen={() => setSelected(n)} />
                  ))}
                </Section>
              </>
            )}
          </div>
        </SheetContent>
      </Sheet>
      {selected && <DatasetDialog dataset={selected} onClose={() => setSelected(null)} />}
    </>
  );
}

function Section({
  title,
  count,
  hint,
  children,
}: { title: string; count: number; hint: string; children: ReactNode }) {
  return (
    <section aria-label={title}>
      <div className="mb-2.5 flex items-baseline justify-between gap-2">
        <h3 className="text-sm font-semibold">
          {title} <span className="font-normal text-muted-foreground">{count}</span>
        </h3>
        <p className="truncate text-xs text-muted-foreground">{hint}</p>
      </div>
      <div className="space-y-2.5">{children}</div>
    </section>
  );
}

const cardClass =
  "group block w-full rounded-xl border bg-card p-3.5 text-left shadow-soft outline-none transition hover:border-primary/35 hover:shadow-lift focus-visible:ring-[3px] focus-visible:ring-ring/45";

function TableCard({ table, onOpen }: { table: TableDataset; onOpen: () => void }) {
  const shown = table.columns.slice(0, 6);
  const preview = toTable([table.columns.slice(0, 5), ...table.preview.slice(0, 3)]);
  return (
    <button type="button" onClick={onOpen} className={cardClass} aria-label={`Open ${table.name}`}>
      <div className="flex items-start gap-3">
        <span className="grid size-8 shrink-0 place-items-center rounded-lg bg-sheet-soft text-sheet">
          <TableIcon className="size-4" />
        </span>
        <div className="min-w-0 flex-1">
          <div className="flex items-baseline justify-between gap-2">
            <p className="truncate font-mono text-sm font-medium">{table.name}</p>
            <span className="shrink-0 text-xs text-muted-foreground tabular-nums">
              {table.rows.toLocaleString("en-US")} rows · {table.columns.length} columns
            </span>
          </div>
          <p className="mt-0.5 text-xs leading-5 text-muted-foreground">{table.description}</p>
        </div>
        <ChevronRightIcon className="mt-1 size-4 shrink-0 text-muted-foreground transition-transform group-hover:translate-x-0.5" />
      </div>
      <div className="mt-2.5 flex flex-wrap gap-1">
        {shown.map((c) => (
          <span
            key={c}
            className="rounded-md bg-secondary px-1.5 py-0.5 font-mono text-[0.6875rem] text-secondary-foreground"
          >
            {c}
          </span>
        ))}
        {table.columns.length > shown.length && (
          <span className="rounded-md px-1.5 py-0.5 text-[0.6875rem] text-muted-foreground">
            +{table.columns.length - shown.length} more
          </span>
        )}
      </div>
      <div className="mt-2.5 overflow-hidden rounded-lg border">
        <table className="w-full table-fixed text-[0.6875rem]">
          <thead className="bg-muted/70 text-muted-foreground">
            <tr>
              {preview.columns.map((col) => (
                <th key={col.key} className="truncate px-2 py-1 text-left font-medium">
                  {col.name}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {preview.rows.map((row) => (
              <tr key={row.line} className="border-t border-border/70">
                {preview.columns.map((col) => (
                  <td
                    key={col.key}
                    className={cn(
                      "truncate px-2 py-1",
                      isNumeric(row.cells[col.index] ?? "") && "text-right tabular-nums",
                    )}
                  >
                    {row.cells[col.index]}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </button>
  );
}

function NoteCard({ note, onOpen }: { note: NoteDataset; onOpen: () => void }) {
  return (
    <button type="button" onClick={onOpen} className={cardClass} aria-label={`Open ${note.title}`}>
      <div className="flex items-start gap-3">
        <span className="grid size-8 shrink-0 place-items-center rounded-lg bg-primary-soft text-primary">
          <FileTextIcon className="size-4" />
        </span>
        <div className="min-w-0 flex-1">
          <div className="flex items-baseline justify-between gap-2">
            <p className="truncate text-sm font-medium">{note.title}</p>
            <span className="shrink-0 text-xs text-muted-foreground tabular-nums">
              {note.words.toLocaleString("en-US")} words
            </span>
          </div>
          <p className="mt-0.5 line-clamp-2 text-xs leading-5 text-muted-foreground">{note.description}</p>
          <p className="mt-1 font-mono text-[0.6875rem] text-muted-foreground/80">{note.name}</p>
        </div>
        <ChevronRightIcon className="mt-1 size-4 shrink-0 text-muted-foreground transition-transform group-hover:translate-x-0.5" />
      </div>
    </button>
  );
}

function DatasetDialog({ dataset, onClose }: { dataset: Dataset; onClose: () => void }) {
  const [text, setText] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  // Only the latest request may set state (a retry, or the dialog closing, makes older ones stale).
  const request = useRef(0);

  const load = useCallback(() => {
    const id = ++request.current;
    setText(null);
    setError(null);
    getDataText(dataset.name).then(
      (t) => id === request.current && setText(t),
      (e: unknown) =>
        id === request.current && setError(e instanceof Error ? e.message : "Couldn't load this file."),
    );
  }, [dataset.name]);

  useEffect(() => {
    load();
    return () => {
      request.current++;
    };
  }, [load]);

  const isTable = dataset.kind === "table";
  return (
    <Dialog open onOpenChange={(open) => !open && onClose()}>
      <DialogContent className="flex h-[85dvh] max-w-5xl flex-col gap-0 p-0">
        <DialogHeader className="border-b px-5 py-4 pr-12">
          <DialogTitle className={cn(isTable && "font-mono")}>
            {isTable ? dataset.name : dataset.title}
          </DialogTitle>
          <DialogDescription>
            {isTable
              ? `${dataset.description} ${dataset.rows.toLocaleString("en-US")} rows${dataset.rows > MAX_ROWS ? `, the first ${MAX_ROWS} shown` : ""}.`
              : `${dataset.name} · ${dataset.words.toLocaleString("en-US")} words`}
          </DialogDescription>
        </DialogHeader>
        <div className="min-h-0 flex-1 overflow-auto">
          {error ? (
            <div className="p-5">
              <Alert variant="destructive">
                <span className="flex-1">{error}</span>
                <Button size="sm" variant="outline" onClick={load}>
                  <RotateCwIcon />
                  Retry
                </Button>
              </Alert>
            </div>
          ) : text === null ? (
            <div className="space-y-2 p-5">
              {PLACEHOLDER_ROWS.map((n) => (
                <Skeleton key={n} className="h-6" />
              ))}
            </div>
          ) : isTable ? (
            <CsvTable text={text} />
          ) : (
            <div className="mx-auto max-w-3xl px-6 py-6">
              <Markdown text={text} />
            </div>
          )}
        </div>
      </DialogContent>
    </Dialog>
  );
}

function CsvTable({ text }: { text: string }) {
  const { columns, rows, numeric } = useMemo(() => {
    const table = toTable(parseCsv(text, MAX_ROWS + 1));
    // A column is numeric when its first 50 non-empty cells are numbers.
    const sample = table.rows.slice(0, 50);
    const numeric = new Set(
      table.columns
        .filter((col) => sample.every((r) => !r.cells[col.index] || isNumeric(r.cells[col.index])))
        .map((col) => col.key),
    );
    return { ...table, numeric };
  }, [text]);
  if (!columns.length) return <p className="p-5 text-sm text-muted-foreground">This file is empty.</p>;
  return (
    <table className="w-full border-separate border-spacing-0 text-xs">
      <thead className="sticky top-0 z-10">
        <tr>
          <th className="border-b bg-muted px-3 py-2 text-right font-medium text-muted-foreground/70">#</th>
          {columns.map((col) => (
            <th
              key={col.key}
              className={cn(
                "border-b bg-muted px-3 py-2 font-mono font-medium whitespace-nowrap text-muted-foreground",
                numeric.has(col.key) ? "text-right" : "text-left",
              )}
            >
              {col.name}
            </th>
          ))}
        </tr>
      </thead>
      <tbody>
        {rows.map((row) => (
          <tr key={row.line} className="hover:bg-muted/40">
            <td className="border-b border-border/60 px-3 py-1.5 text-right text-muted-foreground/70 tabular-nums">
              {row.line}
            </td>
            {columns.map((col) => (
              <td
                key={col.key}
                className={cn(
                  "border-b border-border/60 px-3 py-1.5 whitespace-nowrap",
                  numeric.has(col.key) && "text-right tabular-nums",
                )}
              >
                {row.cells[col.index]}
              </td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  );
}
