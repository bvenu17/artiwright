import { Logo } from "@/components/Logo";
import { Markdown } from "@/components/Markdown";
import { agentName } from "@/lib/labels";
import { cn } from "@/lib/utils";
import type { ReactNode } from "react";

/** The person's message, on the right. */
export function UserBubble({ text }: { text: string }) {
  return (
    <div className="flex justify-end animate-step-in">
      <div className="max-w-[85%] rounded-2xl rounded-br-md bg-secondary px-4 py-2.5 text-[0.9375rem] leading-relaxed whitespace-pre-wrap text-secondary-foreground sm:max-w-[75%]">
        {text}
      </div>
    </div>
  );
}

/** The assistant's side of a turn: an avatar and name, then whatever the turn shows. */
export function AssistantMessage({
  agent,
  meta,
  children,
}: { agent: string; meta?: ReactNode; children: ReactNode }) {
  return (
    <div>
      <div className="flex h-7 items-center gap-2.5 text-sm">
        <Logo className="size-7 rounded-lg" />
        <span className="font-semibold">{agentName(agent)}</span>
        {meta}
      </div>
      {/* Indented under the avatar on wider screens; full width on phones. */}
      <div className="mt-3 min-w-0 space-y-3 sm:pl-10">{children}</div>
    </div>
  );
}

/** One agent's reply. When a turn has replies from several agents, each after the first is labeled. */
export function Reply({ text, agent, labeled }: { text: string; agent: string; labeled?: boolean }) {
  return (
    <div className={cn("animate-step-in", labeled && "border-t border-border/70 pt-3")}>
      {labeled && <p className="mb-1.5 text-xs font-medium text-muted-foreground">{agentName(agent)}</p>}
      <Markdown text={text} />
    </div>
  );
}
