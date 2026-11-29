import { Logo } from "@/components/Logo";
import { ThemeToggle } from "@/components/ThemeToggle";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogTitle,
} from "@/components/ui/alert-dialog";
import { Button } from "@/components/ui/button";
import { Tooltip } from "@/components/ui/tooltip";
import type { ChatSummary } from "@/hooks/useChat";
import type { Theme } from "@/hooks/useTheme";
import { relativeTime } from "@/lib/format";
import { cn } from "@/lib/utils";
import { MessageSquareIcon, PanelLeftCloseIcon, PlusIcon, Trash2Icon } from "lucide-react";
import { useState } from "react";

interface SidebarProps {
  chats: ChatSummary[];
  currentId: string | null;
  running: boolean;
  listError: string | null;
  theme: Theme;
  onTheme: (theme: Theme) => void;
  onNew: () => void;
  onSelect: (id: string) => void;
  onDelete: (id: string) => void;
  onCollapse?: () => void;
}

export function Sidebar({
  chats,
  currentId,
  running,
  listError,
  theme,
  onTheme,
  onNew,
  onSelect,
  onDelete,
  onCollapse,
}: SidebarProps) {
  const [confirm, setConfirm] = useState<ChatSummary | null>(null);

  return (
    <nav aria-label="Chats" className="flex h-full w-full flex-col bg-sidebar">
      <div className="flex h-14 items-center gap-2.5 px-4">
        <Logo className="size-7 rounded-lg" />
        <span className="flex-1 truncate text-[0.9375rem] font-semibold tracking-tight">
          Brightline assistant
        </span>
        {onCollapse && (
          <Tooltip label="Hide sidebar">
            <Button
              variant="ghost"
              size="icon-sm"
              onClick={onCollapse}
              aria-label="Hide sidebar"
              className="text-muted-foreground"
            >
              <PanelLeftCloseIcon />
            </Button>
          </Tooltip>
        )}
      </div>

      <div className="px-3 pb-2">
        <Button variant="outline" className="w-full justify-start" onClick={onNew}>
          <PlusIcon />
          New chat
        </Button>
      </div>

      <div className="min-h-0 flex-1 overflow-y-auto px-3 pb-3">
        <p className="px-2 pt-3 pb-1.5 text-[0.6875rem] font-medium tracking-wide text-muted-foreground uppercase">
          Recent
        </p>
        {listError && chats.length === 0 ? (
          <p className="px-2 py-2 text-xs text-muted-foreground">Couldn't load your chats.</p>
        ) : chats.length === 0 ? (
          <p className="px-2 py-2 text-xs leading-5 text-muted-foreground">Your chats will show up here.</p>
        ) : (
          <ul className="space-y-0.5">
            {chats.map((chat) => {
              const active = chat.id === currentId;
              return (
                <li key={chat.id} className="group relative">
                  <button
                    type="button"
                    onClick={() => onSelect(chat.id)}
                    aria-current={active ? "page" : undefined}
                    className={cn(
                      "flex w-full items-center gap-2.5 rounded-lg px-2 py-2 pr-9 text-left outline-none transition-colors focus-visible:ring-[3px] focus-visible:ring-ring/45",
                      active ? "bg-accent text-accent-foreground" : "text-foreground/85 hover:bg-accent/70",
                    )}
                  >
                    {active && running ? (
                      <span className="grid size-4 shrink-0 place-items-center" aria-label="Working">
                        <span className="size-2 animate-pulse rounded-full bg-primary" />
                      </span>
                    ) : (
                      <MessageSquareIcon
                        className={cn("size-4 shrink-0", active ? "text-primary" : "text-muted-foreground")}
                      />
                    )}
                    <span className="min-w-0 flex-1">
                      <span className="block truncate text-sm">{chat.title}</span>
                      <span className="block text-[0.6875rem] text-muted-foreground">
                        {relativeTime(chat.updatedAt)}
                      </span>
                    </span>
                  </button>
                  <Tooltip label="Delete chat" side="right">
                    <button
                      type="button"
                      onClick={() => setConfirm(chat)}
                      aria-label={`Delete “${chat.title}”`}
                      className="absolute top-1/2 right-1.5 grid size-7 -translate-y-1/2 place-items-center rounded-md text-muted-foreground opacity-0 transition outline-none group-hover:opacity-100 hover:bg-background hover:text-destructive focus-visible:opacity-100 focus-visible:ring-[3px] focus-visible:ring-ring/45 max-md:opacity-70"
                    >
                      <Trash2Icon className="size-3.5" />
                    </button>
                  </Tooltip>
                </li>
              );
            })}
          </ul>
        )}
      </div>

      <div className="flex items-center justify-between gap-2 border-t border-sidebar-border px-4 py-3">
        <p className="text-[0.6875rem] leading-4 text-muted-foreground">
          Built with Google ADK
          <br />
          and Artiwright
        </p>
        <ThemeToggle theme={theme} onChange={onTheme} />
      </div>

      <AlertDialog open={confirm !== null} onOpenChange={(open) => !open && setConfirm(null)}>
        <AlertDialogContent>
          <AlertDialogTitle>Delete this chat?</AlertDialogTitle>
          <AlertDialogDescription>
            “{confirm?.title}” and its messages will be deleted. Files you downloaded stay on your computer.
          </AlertDialogDescription>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancel</AlertDialogCancel>
            <AlertDialogAction
              onClick={() => {
                if (confirm) onDelete(confirm.id);
                setConfirm(null);
              }}
            >
              Delete
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </nav>
  );
}
