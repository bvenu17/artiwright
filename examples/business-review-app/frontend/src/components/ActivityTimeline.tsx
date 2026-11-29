import { Markdown } from "@/components/Markdown";
import { Badge } from "@/components/ui/badge";
import {
  type Call,
  type Detail,
  type Step,
  type Turn,
  hasDetails,
  keyedDetails,
  stepCount,
  stepStatus,
} from "@/lib/events";
import { formatClock } from "@/lib/format";
import { type StepIcon, agentName } from "@/lib/labels";
import { sqlTokens } from "@/lib/sql";
import { cn } from "@/lib/utils";
import {
  ActivityIcon,
  BookOpenIcon,
  ChevronDownIcon,
  CircleCheckIcon,
  CornerDownRightIcon,
  DatabaseIcon,
  EyeIcon,
  FileIcon,
  FolderOpenIcon,
  ForwardIcon,
  LayoutTemplateIcon,
  ListChecksIcon,
  LoaderCircleIcon,
  type LucideIcon,
  MessageSquareTextIcon,
  NotebookPenIcon,
  OctagonXIcon,
  Redo2Icon,
  SaveIcon,
  ScanSearchIcon,
  SearchIcon,
  SquareIcon,
  TableIcon,
  TriangleAlertIcon,
  Undo2Icon,
  WrenchIcon,
} from "lucide-react";
import { type ReactNode, useEffect, useId, useState } from "react";

const ICONS: Record<StepIcon, LucideIcon> = {
  handoff: ForwardIcon,
  query: DatabaseIcon,
  search: SearchIcon,
  import: TableIcon,
  build: LayoutTemplateIcon,
  look: EyeIcon,
  check: ListChecksIcon,
  save: SaveIcon,
  help: BookOpenIcon,
  inspect: ScanSearchIcon,
  status: ActivityIcon,
  open: FolderOpenIcon,
  undo: Undo2Icon,
  redo: Redo2Icon,
  brief: NotebookPenIcon,
  note: MessageSquareTextIcon,
  tool: WrenchIcon,
};

/**
 * What the agents did for one message. While the turn runs: a live card with a timer and each step
 * as it happens. When it ends: one line ("Done in 1:18 · 12 steps") that expands to the same list.
 */
export function ActivityTimeline({ turn, now }: { turn: Turn; now: number }) {
  const running = turn.status === "running";
  const [open, setOpen] = useState(running);
  const listId = useId();

  // Collapse when the turn ends; expand again if a new run starts in this card.
  useEffect(() => setOpen(running), [running]);

  const elapsed = running ? Math.max(0, now - (turn.clientStart ?? now)) : (turn.duration ?? turn.lastAt);
  const count = stepCount(turn);
  const fixed = turn.steps.filter((s) => stepStatus(s) === "error").length;
  const current = running ? turn.steps.at(-1) : undefined;

  let icon: ReactNode;
  let summary: ReactNode;
  if (running) {
    icon = <LoaderCircleIcon className="size-4 animate-spin text-primary" />;
    summary = (
      <span className="flex min-w-0 items-baseline gap-2">
        <span className="font-medium text-foreground">Working…</span>
        {current && <span className="truncate text-muted-foreground">{current.label}</span>}
      </span>
    );
  } else {
    const steps = `${count} ${count === 1 ? "step" : "steps"}`;
    const [verb, Icon, tone] =
      turn.status === "stopped"
        ? ["Stopped after", SquareIcon, "text-muted-foreground"]
        : turn.status === "error"
          ? ["Ended with an error after", OctagonXIcon, "text-destructive"]
          : ["Done in", CircleCheckIcon, "text-primary"];
    icon = <Icon className={cn("size-4", tone, turn.status === "stopped" && "size-3.5 fill-current")} />;
    summary = (
      <span className="truncate">
        <span className="font-medium text-foreground">
          {verb} {formatClock(elapsed)}
        </span>
        <span className="text-muted-foreground"> · {steps}</span>
        {fixed > 0 && <span className="text-warning"> · {fixed} needed a fix</span>}
      </span>
    );
  }

  return (
    <div
      className={cn(
        "overflow-hidden rounded-xl border bg-card text-sm transition-shadow duration-300",
        running ? "shadow-soft" : "shadow-none",
      )}
    >
      <button
        type="button"
        onClick={() => setOpen((v) => !v)}
        aria-expanded={open}
        aria-controls={listId}
        className="flex w-full items-center gap-2.5 px-3.5 py-2.5 text-left outline-none transition-colors hover:bg-accent/50 focus-visible:bg-accent/60 focus-visible:ring-[3px] focus-visible:ring-ring/30 focus-visible:ring-inset"
      >
        <span className="grid size-5 place-items-center">{icon}</span>
        <span className="min-w-0 flex-1">{summary}</span>
        {running && (
          <span
            className="font-mono text-xs tabular-nums text-muted-foreground"
            aria-label={`Elapsed ${formatClock(elapsed)}`}
          >
            {formatClock(elapsed)}
          </span>
        )}
        <ChevronDownIcon
          className={cn(
            "size-4 text-muted-foreground transition-transform duration-200",
            open && "rotate-180",
          )}
          aria-hidden
        />
      </button>

      <div
        id={listId}
        className={cn(
          "grid transition-[grid-template-rows] duration-300 ease-out",
          open ? "grid-rows-[1fr]" : "grid-rows-[0fr]",
        )}
      >
        <div className="min-h-0 overflow-hidden" inert={!open || undefined}>
          <div className="border-t px-3.5 py-3">
            {turn.steps.length === 0 ? (
              <p className="flex items-center gap-2 py-0.5 text-muted-foreground">
                <span className="size-1.5 animate-pulse rounded-full bg-primary" />
                {running ? "Reading your message…" : "No steps were recorded."}
              </p>
            ) : (
              <ol className="relative" aria-live={running ? "polite" : undefined}>
                {turn.steps.map((step, i) => (
                  <StepRow key={step.id} step={step} last={i === turn.steps.length - 1} live={running} />
                ))}
              </ol>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

function StepRow({ step, last, live }: { step: Step; last: boolean; live: boolean }) {
  const [open, setOpen] = useState(false);
  const status = stepStatus(step);
  const Icon = ICONS[step.icon];
  const expandable = hasDetails(step);
  const detailsId = useId();
  const running = status === "running" && live;

  const row = (
    <>
      <span className="min-w-0 flex-1">
        <span className="flex flex-wrap items-center gap-x-2 gap-y-1">
          <span className={cn("font-medium", running ? "text-foreground" : "text-foreground/90")}>
            {step.label}
          </span>
          {step.calls.length > 1 && (
            <span className="font-mono text-xs text-muted-foreground tabular-nums">×{step.calls.length}</span>
          )}
          <Badge variant="outline" className="font-normal">
            {agentName(step.agent)}
          </Badge>
          {status === "error" && (
            <Badge variant="warning">
              <TriangleAlertIcon className="size-3" />
              needed a fix
            </Badge>
          )}
        </span>
      </span>
      <span className="pt-0.5 font-mono text-xs text-muted-foreground tabular-nums">
        {formatClock(step.at)}
      </span>
      {expandable && (
        <ChevronDownIcon
          className={cn(
            "mt-0.5 size-4 text-muted-foreground transition-transform duration-200",
            open && "rotate-180",
          )}
          aria-hidden
        />
      )}
    </>
  );

  return (
    <li className="relative flex gap-3 pb-1 animate-step-in last:pb-0">
      {!last && <span className="absolute top-7 bottom-0 left-[0.6875rem] w-px bg-border" aria-hidden />}
      <span
        className={cn(
          "relative z-10 mt-1 grid size-6 shrink-0 place-items-center rounded-full border bg-card transition-colors",
          running && "border-primary/40 bg-primary-soft text-primary",
          status === "error" && "border-warning/40 bg-warning-soft text-warning",
          !running && status !== "error" && "text-muted-foreground",
        )}
      >
        {running ? <LoaderCircleIcon className="size-3.5 animate-spin" /> : <Icon className="size-3.5" />}
      </span>
      <div className="min-w-0 flex-1">
        {expandable ? (
          <button
            type="button"
            onClick={() => setOpen((v) => !v)}
            aria-expanded={open}
            aria-controls={detailsId}
            className="-mx-2 flex w-[calc(100%+1rem)] items-start gap-2 rounded-md px-2 py-1.5 text-left outline-none transition-colors hover:bg-accent/60 focus-visible:ring-[3px] focus-visible:ring-ring/40"
          >
            {row}
          </button>
        ) : (
          <div className="flex items-start gap-2 py-1.5">{row}</div>
        )}
        {expandable && open && (
          <div id={detailsId} className="mt-1 mb-2 space-y-3 animate-step-in">
            {step.calls.map((call, i) => (
              <CallDetails key={call.id} call={call} index={step.calls.length > 1 ? i + 1 : undefined} />
            ))}
          </div>
        )}
      </div>
    </li>
  );
}

function CallDetails({ call, index }: { call: Call; index?: number }) {
  return (
    <div className={cn("space-y-2", index !== undefined && "rounded-lg border border-border/70 p-2.5")}>
      {index !== undefined && (
        <p className="text-[0.6875rem] font-medium tracking-wide text-muted-foreground uppercase">
          Call {index}
        </p>
      )}
      {keyedDetails(call.details).map(({ key, detail }) => (
        <DetailView key={key} detail={detail} />
      ))}
      {call.problem && (
        <div className="flex gap-2 rounded-md bg-warning-soft px-2.5 py-2 text-xs text-foreground">
          <TriangleAlertIcon className="mt-0.5 size-3.5 shrink-0 text-warning" />
          <span>
            <span className="font-medium">Needed a fix: </span>
            {call.problem}
          </span>
        </div>
      )}
      {call.outcome && (
        <p className="flex items-center gap-1.5 text-xs text-muted-foreground">
          <CornerDownRightIcon className="size-3.5" />
          {call.outcome}
        </p>
      )}
    </div>
  );
}

function DetailView({ detail }: { detail: Detail }) {
  switch (detail.kind) {
    case "code":
      return (
        <div>
          <p className="mb-1 text-[0.6875rem] font-medium tracking-wide text-muted-foreground uppercase">
            {detail.label}
          </p>
          <pre className="max-h-64 overflow-auto rounded-lg border bg-code px-3 py-2 font-mono text-xs leading-5 whitespace-pre-wrap">
            {detail.language === "sql" ? <Sql text={detail.text} /> : detail.text}
          </pre>
        </div>
      );
    case "text":
      return (
        <p className="text-xs">
          <span className="text-muted-foreground">{detail.label}: </span>
          <span className="font-medium">{detail.text}</span>
        </p>
      );
    case "file":
      return (
        <p className="flex items-center gap-1.5 text-xs">
          <FileIcon className="size-3.5 text-muted-foreground" />
          <span className="text-muted-foreground">{detail.label}:</span>
          <span className="font-mono">{detail.text}</span>
        </p>
      );
    case "markdown":
      return (
        <div className="max-h-96 overflow-auto rounded-lg border bg-background px-3.5 py-3">
          <Markdown text={detail.text} compact />
        </div>
      );
  }
}

/** Light SQL highlighting: keywords in the accent color, strings in green. */
function Sql({ text }: { text: string }) {
  return (
    <>
      {sqlTokens(text).map((token) => (
        <span
          key={token.at}
          className={cn(
            token.kind === "keyword" && "font-semibold text-primary",
            token.kind === "string" && "text-sheet",
          )}
        >
          {token.text}
        </span>
      ))}
    </>
  );
}
