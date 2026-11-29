import { Button } from "@/components/ui/button";
import { Tooltip } from "@/components/ui/tooltip";
import { ArrowUpIcon, SquareIcon } from "lucide-react";
import { type FormEvent, type KeyboardEvent, useEffect, useRef, useState } from "react";

interface ComposerProps {
  running: boolean;
  disabled?: boolean;
  onSend: (text: string) => void;
  onStop: () => void;
  focusKey?: string | null;
}

const MAX_HEIGHT = 208;

/** Sizes the box to its text, up to MAX_HEIGHT, then scrolls. */
function fitHeight(el: HTMLTextAreaElement | null): void {
  if (!el) return;
  el.style.height = "auto";
  el.style.height = `${Math.min(el.scrollHeight, MAX_HEIGHT)}px`;
  el.style.overflowY = el.scrollHeight > MAX_HEIGHT ? "auto" : "hidden";
}

const NOT_FOCUSED = Symbol("not focused");

/** The message box: grows with the text, Enter sends, Shift+Enter adds a line, Stop while running. */
export function Composer({ running, disabled, onSend, onStop, focusKey }: ComposerProps) {
  const [text, setText] = useState("");
  const ref = useRef<HTMLTextAreaElement>(null);

  const focusedFor = useRef<string | null | undefined | typeof NOT_FOCUSED>(NOT_FOCUSED);

  // Wrapping changes with the width (sidebar toggles, window resizes, the font arriving).
  useEffect(() => {
    const el = ref.current;
    if (!el || !("ResizeObserver" in window)) return;
    let width = el.clientWidth;
    const observer = new ResizeObserver(() => {
      if (el.clientWidth !== width) {
        width = el.clientWidth;
        fitHeight(el);
      }
    });
    observer.observe(el);
    void document.fonts?.ready.then(() => fitHeight(el));
    return () => observer.disconnect();
  }, []);

  // Focus the box on a new or switched chat, on screens with a keyboard.
  useEffect(() => {
    if (focusedFor.current === focusKey) return;
    focusedFor.current = focusKey;
    if (window.matchMedia("(pointer: fine)").matches) ref.current?.focus();
  }, [focusKey]);

  const canSend = text.trim().length > 0 && !running && !disabled;

  const submit = (e?: FormEvent) => {
    e?.preventDefault();
    if (!canSend) return;
    onSend(text);
    setText("");
    // An empty box is one line high: its natural ("auto") height.
    if (ref.current) {
      ref.current.style.height = "auto";
      ref.current.style.overflowY = "hidden";
    }
  };

  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      submit();
    }
  };

  return (
    <form onSubmit={submit} className="mx-auto w-full max-w-3xl px-3 pb-3 sm:px-4 sm:pb-4">
      <div className="flex items-end gap-2 rounded-2xl border bg-card p-2 shadow-soft transition focus-within:border-ring/50 focus-within:ring-[3px] focus-within:ring-ring/15">
        <label htmlFor="composer" className="sr-only">
          Message
        </label>
        <textarea
          id="composer"
          ref={ref}
          rows={1}
          value={text}
          onChange={(e) => {
            setText(e.target.value);
            // The box already shows the new text here, so it can be measured right away.
            fitHeight(e.currentTarget);
          }}
          onKeyDown={onKeyDown}
          placeholder="Ask a question or request a deck…"
          className="max-h-52 min-h-10 flex-1 resize-none bg-transparent px-2.5 py-2 text-[0.9375rem] leading-6 outline-none placeholder:text-muted-foreground/80"
        />
        {running ? (
          <Tooltip label="Stop" side="top">
            <Button
              type="button"
              size="icon"
              variant="secondary"
              onClick={onStop}
              aria-label="Stop"
              className="rounded-xl"
            >
              <SquareIcon className="size-3.5 fill-current" />
            </Button>
          </Tooltip>
        ) : (
          <Button type="submit" size="icon" disabled={!canSend} aria-label="Send" className="rounded-xl">
            <ArrowUpIcon />
          </Button>
        )}
      </div>
      <p className="mt-2 text-center text-[0.6875rem] text-muted-foreground sm:text-xs">
        Answers come from the sample data · a deck takes two to three minutes
      </p>
    </form>
  );
}
