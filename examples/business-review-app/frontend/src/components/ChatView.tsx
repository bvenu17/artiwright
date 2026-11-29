import { ActivityTimeline } from "@/components/ActivityTimeline";
import { Composer } from "@/components/Composer";
import { FileCard } from "@/components/FileCard";
import { AssistantMessage, Reply, UserBubble } from "@/components/MessageBubble";
import { WelcomeScreen } from "@/components/WelcomeScreen";
import { Alert } from "@/components/ui/alert";
import { Button } from "@/components/ui/button";
import { Skeleton } from "@/components/ui/skeleton";
import { useNow } from "@/hooks/useNow";
import type { Turn } from "@/lib/events";
import { ArrowDownIcon, CircleAlertIcon, RotateCwIcon } from "lucide-react";
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";

interface ChatViewProps {
  user: string;
  sessionId: string | null;
  turns: Turn[];
  running: boolean;
  restoring: boolean;
  loadError: string | null;
  dataSummary: string;
  onSend: (text: string) => void;
  onStop: () => void;
  onRetry: (turn: Turn) => void;
  onReload: () => void;
  onOpenData: () => void;
}

export function ChatView(props: ChatViewProps) {
  const {
    user,
    sessionId,
    turns,
    running,
    restoring,
    loadError,
    dataSummary,
    onSend,
    onStop,
    onRetry,
    onReload,
    onOpenData,
  } = props;
  const scroller = useRef<HTMLDivElement>(null);
  const pinned = useRef(true);
  const [showJump, setShowJump] = useState(false);
  const now = useNow(running);

  const onScroll = useCallback(() => {
    const el = scroller.current;
    if (!el) return;
    const distance = el.scrollHeight - el.scrollTop - el.clientHeight;
    pinned.current = distance < 120;
    setShowJump(distance > 400);
  }, []);

  const toBottom = useCallback((smooth: boolean) => {
    const el = scroller.current;
    if (el) el.scrollTo({ top: el.scrollHeight, behavior: smooth ? "smooth" : "auto" });
  }, []);

  const empty = turns.length === 0 && !restoring && !loadError;

  // Follow new steps and replies while the reader is at the bottom; jump there on open. An empty
  // chat (the welcome screen) starts at the top.
  useLayoutEffect(() => {
    if (pinned.current && turns.length) toBottom(false);
  }, [turns, toBottom]);

  // Opening a chat (or starting a new one): follow it from the bottom once its events are in.
  useEffect(() => {
    pinned.current = true;
    if (restoring) return;
    if (empty) scroller.current?.scrollTo({ top: 0 });
    else toBottom(false);
  }, [restoring, empty, toBottom]);

  const send = (text: string) => {
    pinned.current = true;
    onSend(text);
  };

  return (
    <div className="relative flex min-h-0 flex-1 flex-col">
      <div ref={scroller} onScroll={onScroll} className="min-h-0 flex-1 overflow-y-auto overscroll-contain">
        {empty ? (
          <div className="flex min-h-full items-center">
            <WelcomeScreen
              onPick={send}
              onOpenData={onOpenData}
              dataSummary={dataSummary}
              disabled={running}
            />
          </div>
        ) : (
          <div className="mx-auto w-full max-w-3xl space-y-8 px-4 pt-6 pb-10 sm:px-6">
            {restoring && <RestoringSkeleton />}
            {loadError && (
              <Alert variant="destructive">
                <CircleAlertIcon />
                <span className="flex-1">{loadError}</span>
                <Button size="sm" variant="outline" onClick={onReload}>
                  <RotateCwIcon />
                  Retry
                </Button>
              </Alert>
            )}
            {turns.map((turn, i) => (
              <TurnView
                key={turn.id}
                turn={turn}
                user={user}
                sessionId={sessionId}
                now={now}
                isLast={i === turns.length - 1}
                onRetry={onRetry}
              />
            ))}
          </div>
        )}
      </div>

      {showJump && (
        <Button
          variant="outline"
          size="icon-sm"
          aria-label="Scroll to the latest message"
          onClick={() => {
            pinned.current = true;
            toBottom(true);
          }}
          className="absolute bottom-28 left-1/2 z-10 -translate-x-1/2 rounded-full shadow-lift animate-in fade-in-0 zoom-in-95"
        >
          <ArrowDownIcon />
        </Button>
      )}

      <div className="bg-gradient-to-t from-background via-background to-background/0 pt-2">
        <Composer running={running} disabled={restoring} onSend={send} onStop={onStop} focusKey={sessionId} />
      </div>
    </div>
  );
}

function TurnView({
  turn,
  user,
  sessionId,
  now,
  isLast,
  onRetry,
}: {
  turn: Turn;
  user: string;
  sessionId: string | null;
  now: number;
  isLast: boolean;
  onRetry: (turn: Turn) => void;
}) {
  const showTimeline = turn.steps.length > 0 || turn.status === "running";
  const agent = turn.replies.at(-1)?.agent ?? turn.steps.at(-1)?.agent ?? "assistant";
  const firstAgent = turn.replies[0]?.agent;

  return (
    <section className="space-y-4" aria-label="Message and answer">
      {turn.text && <UserBubble text={turn.text} />}
      <AssistantMessage agent={agent}>
        {showTimeline && <ActivityTimeline turn={turn} now={now} />}
        {turn.replies.map((reply, i) => (
          <Reply
            key={reply.id}
            text={reply.text}
            agent={reply.agent}
            labeled={i > 0 && reply.agent !== firstAgent}
          />
        ))}
        {sessionId && turn.files.length > 0 && (
          <div className="space-y-2.5 pt-1">
            {turn.files.map((file) => (
              <FileCard key={`${file.name}@${file.version}`} user={user} session={sessionId} file={file} />
            ))}
          </div>
        )}
        {turn.error && (
          <Alert variant="destructive" className="animate-step-in">
            <CircleAlertIcon />
            <span className="flex-1 leading-5">{turn.error}</span>
            {isLast && turn.text && (
              <Button size="sm" variant="outline" onClick={() => onRetry(turn)} className="-my-1">
                <RotateCwIcon />
                Retry
              </Button>
            )}
          </Alert>
        )}
        {turn.status === "stopped" && turn.replies.length === 0 && (
          <p className="text-sm text-muted-foreground">You stopped this answer.</p>
        )}
        {turn.status === "done" && !turn.error && turn.replies.length === 0 && turn.files.length === 0 && (
          <p className="text-sm text-muted-foreground">The agents finished without a written answer.</p>
        )}
      </AssistantMessage>
    </section>
  );
}

function RestoringSkeleton() {
  return (
    <output className="block space-y-6" aria-label="Loading the chat">
      <div className="flex justify-end">
        <Skeleton className="h-10 w-2/3 rounded-2xl" />
      </div>
      <div className="flex gap-3">
        <Skeleton className="size-7 rounded-lg" />
        <div className="flex-1 space-y-3">
          <Skeleton className="h-4 w-24" />
          <Skeleton className="h-11 rounded-xl" />
          <Skeleton className="h-4 w-5/6" />
          <Skeleton className="h-4 w-3/5" />
        </div>
      </div>
    </output>
  );
}
