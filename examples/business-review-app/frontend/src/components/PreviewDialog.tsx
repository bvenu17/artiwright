import { FILE_STYLE } from "@/components/fileStyle";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogTitle } from "@/components/ui/dialog";
import { Skeleton } from "@/components/ui/skeleton";
import type { FileRef } from "@/lib/events";
import { cn } from "@/lib/utils";
import { ChevronLeftIcon, ChevronRightIcon, DownloadIcon } from "lucide-react";
import { type KeyboardEvent, useEffect, useRef, useState } from "react";

interface PreviewDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  file: FileRef;
  pages: string[];
  loading: boolean;
  start: number;
  downloadUrl: string;
}

/** The file's pages, large, with a thumbnail rail; arrow keys move between pages. */
export function PreviewDialog({
  open,
  onOpenChange,
  file,
  pages,
  loading,
  start,
  downloadUrl,
}: PreviewDialogProps) {
  const [index, setIndex] = useState(start);
  const rail = useRef<HTMLUListElement>(null);
  const { Icon, tile, page } = FILE_STYLE[file.kind];
  const count = pages.length;
  const current = Math.min(index, Math.max(0, count - 1));
  const noun = page[0].toUpperCase() + page.slice(1);

  useEffect(() => {
    rail.current?.querySelector<HTMLElement>(`[data-index="${current}"]`)?.scrollIntoView({
      block: "nearest",
      inline: "nearest",
      behavior: "smooth",
    });
  }, [current]);

  const go = (delta: number) =>
    count && setIndex((i) => Math.min(count - 1, Math.max(0, Math.min(i, count - 1) + delta)));

  const onKeyDown = (e: KeyboardEvent) => {
    if (e.key === "ArrowRight" || e.key === "ArrowDown") {
      e.preventDefault();
      go(1);
    } else if (e.key === "ArrowLeft" || e.key === "ArrowUp") {
      e.preventDefault();
      go(-1);
    } else if (e.key === "Home") {
      setIndex(0);
    } else if (e.key === "End") {
      setIndex(Math.max(0, count - 1));
    }
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-5xl gap-0 overflow-hidden p-0 sm:rounded-2xl" onKeyDown={onKeyDown}>
        <div className="flex items-center gap-3 border-b py-3 pr-12 pl-4">
          <div className={cn("grid size-8 shrink-0 place-items-center rounded-lg", tile)}>
            <Icon className="size-4" />
          </div>
          <div className="min-w-0 flex-1">
            <DialogTitle className="truncate text-sm">{file.name}</DialogTitle>
            <DialogDescription className="text-xs" aria-live="polite">
              {count ? `${noun} ${current + 1} of ${count}` : `Rendering the ${page}s…`}
            </DialogDescription>
          </div>
          <Button asChild variant="outline" size="sm">
            <a href={downloadUrl} download={file.name}>
              <DownloadIcon />
              <span className="max-sm:sr-only">Download</span>
            </a>
          </Button>
        </div>

        <div className="relative bg-muted/60 px-3 py-4 sm:px-14 sm:py-6">
          <div className="mx-auto grid aspect-video max-h-[62dvh] place-items-center overflow-hidden rounded-lg border bg-white shadow-lift">
            {loading || !count ? (
              <Skeleton className="size-full rounded-none" />
            ) : file.kind === "deck" ? (
              <img
                key={pages[current]}
                src={pages[current]}
                alt={`${noun} ${current + 1} of ${file.name}`}
                className="size-full object-contain animate-in fade-in-0 duration-200"
              />
            ) : (
              // Sheets render cropped to their cells: show them at up to twice their size, not stretched.
              <img
                key={pages[current]}
                src={pages[current]}
                alt={`${noun} ${current + 1} of ${file.name}`}
                onLoad={(e) => {
                  e.currentTarget.style.width = `${e.currentTarget.naturalWidth * 2}px`;
                }}
                className="max-h-full max-w-full object-contain p-4 animate-in fade-in-0 duration-200"
              />
            )}
          </div>
          {count > 1 && (
            <>
              <Button
                variant="outline"
                size="icon"
                onClick={() => go(-1)}
                disabled={current === 0}
                aria-label={`Previous ${page}`}
                className="absolute top-1/2 left-2 -translate-y-1/2 rounded-full max-sm:hidden"
              >
                <ChevronLeftIcon />
              </Button>
              <Button
                variant="outline"
                size="icon"
                onClick={() => go(1)}
                disabled={current === count - 1}
                aria-label={`Next ${page}`}
                className="absolute top-1/2 right-2 -translate-y-1/2 rounded-full max-sm:hidden"
              >
                <ChevronRightIcon />
              </Button>
            </>
          )}
        </div>

        <ul ref={rail} className="flex gap-2 overflow-x-auto border-t px-4 py-3" aria-label={`${noun}s`}>
          {loading || !count
            ? [0, 1, 2, 3].map((i) => (
                <li key={i} className="shrink-0">
                  <Skeleton className="aspect-video w-28" />
                </li>
              ))
            : pages.map((src, i) => (
                <li key={src} className="shrink-0">
                  <button
                    type="button"
                    aria-current={i === current ? "true" : undefined}
                    aria-label={`${noun} ${i + 1} of ${count}`}
                    data-index={i}
                    onClick={() => setIndex(i)}
                    className={cn(
                      "relative aspect-video w-24 shrink-0 overflow-hidden rounded-md border bg-white outline-none transition sm:w-28",
                      "focus-visible:ring-[3px] focus-visible:ring-ring/45",
                      i === current
                        ? "ring-2 ring-primary ring-offset-2 ring-offset-popover"
                        : "opacity-70 hover:opacity-100",
                    )}
                  >
                    <img
                      src={src}
                      alt=""
                      loading="lazy"
                      className={cn(
                        "size-full",
                        file.kind === "deck" ? "object-cover" : "object-contain p-1",
                      )}
                    />
                    <span className="absolute right-1 bottom-1 rounded bg-black/60 px-1 font-mono text-[0.625rem] text-white tabular-nums">
                      {i + 1}
                    </span>
                  </button>
                </li>
              ))}
        </ul>
      </DialogContent>
    </Dialog>
  );
}
