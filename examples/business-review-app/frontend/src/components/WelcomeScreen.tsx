import { Logo } from "@/components/Logo";
import {
  ArrowUpRightIcon,
  DatabaseIcon,
  type LucideIcon,
  PresentationIcon,
  ShieldAlertIcon,
  TrendingDownIcon,
  WorkflowIcon,
} from "lucide-react";

const PROMPTS: { text: string; hint: string; Icon: LucideIcon }[] = [
  {
    text: "Make a Q3 business review deck for the leadership team",
    hint: "Deck + workbook",
    Icon: PresentationIcon,
  },
  {
    text: "Which renewals are at risk before the end of the year, and why?",
    hint: "Answer from the CRM",
    Icon: ShieldAlertIcon,
  },
  {
    text: "Build a Q4 pipeline review: a workbook and a short summary deck",
    hint: "Workbook + deck",
    Icon: WorkflowIcon,
  },
  { text: "How did small-business churn change in Q3?", hint: "Answer from finance", Icon: TrendingDownIcon },
];

interface WelcomeScreenProps {
  onPick: (text: string) => void;
  onOpenData: () => void;
  dataSummary: string;
  disabled?: boolean;
}

export function WelcomeScreen({ onPick, onOpenData, dataSummary, disabled }: WelcomeScreenProps) {
  return (
    <div className="mx-auto flex w-full max-w-2xl flex-col items-center px-4 py-8 text-center sm:py-16">
      <Logo className="size-11 rounded-xl shadow-soft animate-in fade-in-0 zoom-in-95 duration-500" />
      <h1 className="mt-5 text-2xl font-semibold tracking-tight text-balance sm:text-[1.75rem]">
        What do you need for the business review?
      </h1>
      <p className="mt-2.5 max-w-lg text-[0.9375rem] leading-relaxed text-pretty text-muted-foreground">
        Ask about revenue, customers, pipeline or headcount, or ask for a PowerPoint deck and Excel workbook.
        Everything comes from Brightline's sample data, a made-up company.
      </p>

      <div className="mt-7 grid w-full gap-2.5 sm:mt-8 sm:grid-cols-2">
        {PROMPTS.map(({ text, hint, Icon }, i) => (
          <button
            key={text}
            type="button"
            disabled={disabled}
            onClick={() => onPick(text)}
            style={{ animationDelay: `${80 + i * 50}ms` }}
            className="group flex animate-step-in items-center gap-3.5 rounded-xl border bg-card p-3.5 text-left shadow-soft outline-none transition hover:-translate-y-0.5 hover:border-primary/35 hover:shadow-lift focus-visible:ring-[3px] focus-visible:ring-ring/45 disabled:pointer-events-none disabled:opacity-50 sm:flex-col sm:items-start sm:gap-3 sm:p-4"
          >
            <span className="flex items-center justify-between sm:w-full">
              <span className="grid size-8 place-items-center rounded-lg bg-primary-soft text-primary">
                <Icon className="size-4" />
              </span>
              <ArrowUpRightIcon className="size-4 text-muted-foreground opacity-0 transition group-hover:opacity-100 group-focus-visible:opacity-100 max-sm:hidden" />
            </span>
            <span className="flex min-w-0 flex-col gap-1 sm:gap-3">
              <span className="text-sm leading-snug font-medium">{text}</span>
              <span className="text-xs text-muted-foreground">{hint}</span>
            </span>
          </button>
        ))}
      </div>

      <button
        type="button"
        onClick={onOpenData}
        className="mt-6 inline-flex items-center gap-1.5 rounded-full px-3 py-1.5 text-xs text-muted-foreground outline-none transition hover:bg-accent hover:text-foreground focus-visible:ring-[3px] focus-visible:ring-ring/45"
      >
        <DatabaseIcon className="size-3.5" />
        {dataSummary}
      </button>
    </div>
  );
}
