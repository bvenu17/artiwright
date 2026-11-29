import { ChatView } from "@/components/ChatView";
import { DataSheet } from "@/components/DataSheet";
import { Sidebar } from "@/components/Sidebar";
import { Button } from "@/components/ui/button";
import { Sheet, SheetContent, SheetDescription, SheetTitle } from "@/components/ui/sheet";
import { Tooltip, TooltipProvider } from "@/components/ui/tooltip";
import { useChat } from "@/hooks/useChat";
import { useMediaQuery } from "@/hooks/useMediaQuery";
import { useTheme } from "@/hooks/useTheme";
import { listData } from "@/lib/api";
import { KEYS, readStore, writeStore } from "@/lib/storage";
import type { Dataset } from "@/lib/types";
import { cn } from "@/lib/utils";
import { DatabaseIcon, PanelLeftIcon, SquarePenIcon } from "lucide-react";
import { useCallback, useEffect, useState } from "react";

function useDatasets() {
  const [datasets, setDatasets] = useState<Dataset[] | null>(null);
  const [error, setError] = useState<string | null>(null);
  const load = useCallback(() => {
    setError(null);
    listData().then(setDatasets, (e: unknown) =>
      setError(e instanceof Error ? e.message : "Couldn't load the data."),
    );
  }, []);
  useEffect(() => {
    load();
  }, [load]);
  return { datasets, error, reload: load };
}

function summarize(datasets: Dataset[] | null): string {
  if (!datasets) return "4 tables · 4 notes";
  const tables = datasets.filter((d) => d.kind === "table").length;
  const notes = datasets.length - tables;
  return `${tables} ${tables === 1 ? "table" : "tables"} · ${notes} ${notes === 1 ? "note" : "notes"}`;
}

export default function App() {
  const chat = useChat();
  const [theme, setTheme] = useTheme();
  const data = useDatasets();
  const desktop = useMediaQuery("(min-width: 768px)");
  const [sidebarOpen, setSidebarOpen] = useState(() => readStore(KEYS.sidebar) !== "closed");
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [dataOpen, setDataOpen] = useState(false);

  const toggleSidebar = () => {
    if (!desktop) return setDrawerOpen(true);
    setSidebarOpen((open) => {
      writeStore(KEYS.sidebar, open ? "closed" : null);
      return !open;
    });
  };

  const closeDrawer =
    <T extends unknown[]>(fn: (...args: T) => void) =>
    (...args: T) => {
      setDrawerOpen(false);
      fn(...args);
    };

  const sidebar = (mobile: boolean) => (
    <Sidebar
      chats={chat.chats}
      currentId={chat.sessionId}
      running={chat.running}
      listError={chat.listError}
      theme={theme}
      onTheme={setTheme}
      onNew={mobile ? closeDrawer(chat.newChat) : chat.newChat}
      onSelect={mobile ? closeDrawer(chat.openSession) : chat.openSession}
      onDelete={chat.removeSession}
      onCollapse={mobile ? undefined : toggleSidebar}
    />
  );

  const title = chat.title || (chat.sessionId ? "Untitled chat" : "New chat");

  return (
    <TooltipProvider delayDuration={350} skipDelayDuration={150}>
      <div className="flex h-dvh overflow-hidden bg-background">
        <aside
          aria-hidden={!sidebarOpen || undefined}
          inert={!sidebarOpen || undefined}
          className={cn(
            "hidden w-72 shrink-0 border-r border-sidebar-border transition-[margin] duration-300 ease-out md:block",
            !sidebarOpen && "-ml-72",
          )}
        >
          {sidebar(false)}
        </aside>

        <Sheet open={drawerOpen && !desktop} onOpenChange={setDrawerOpen}>
          <SheetContent side="left" showClose={false} className="p-0" aria-describedby={undefined}>
            <SheetTitle className="sr-only">Chats</SheetTitle>
            <SheetDescription className="sr-only">Your chats with the Brightline assistant</SheetDescription>
            {sidebar(true)}
          </SheetContent>
        </Sheet>

        <main className="flex min-w-0 flex-1 flex-col">
          <header className="flex h-14 shrink-0 items-center gap-1.5 border-b px-2.5 sm:px-4">
            {(!desktop || !sidebarOpen) && (
              <Tooltip label={desktop ? "Show sidebar" : "Chats"}>
                <Button
                  variant="ghost"
                  size="icon-sm"
                  onClick={toggleSidebar}
                  aria-label={desktop ? "Show sidebar" : "Open chats"}
                >
                  <PanelLeftIcon />
                </Button>
              </Tooltip>
            )}
            {(!desktop || !sidebarOpen) && (
              <Tooltip label="New chat">
                <Button variant="ghost" size="icon-sm" onClick={chat.newChat} aria-label="New chat">
                  <SquarePenIcon />
                </Button>
              </Tooltip>
            )}
            <h1 className="min-w-0 flex-1 truncate px-1.5 text-sm font-medium" title={title}>
              {title}
            </h1>
            <Button variant="outline" size="sm" onClick={() => setDataOpen(true)} aria-haspopup="dialog">
              <DatabaseIcon />
              Data
            </Button>
          </header>

          <ChatView
            user={chat.user}
            sessionId={chat.sessionId}
            turns={chat.turns}
            running={chat.running}
            restoring={chat.restoring}
            loadError={chat.loadError}
            dataSummary={summarize(data.datasets)}
            onSend={chat.send}
            onStop={chat.stop}
            onRetry={chat.retry}
            onReload={() => chat.sessionId && chat.openSession(chat.sessionId)}
            onOpenData={() => setDataOpen(true)}
          />
        </main>

        <DataSheet
          open={dataOpen}
          onOpenChange={setDataOpen}
          datasets={data.datasets}
          error={data.error}
          onRetry={data.reload}
        />
      </div>
    </TooltipProvider>
  );
}
