import { PreviewDialog } from "@/components/PreviewDialog";
import { FILE_STYLE } from "@/components/fileStyle";
import { Button } from "@/components/ui/button";
import { Skeleton } from "@/components/ui/skeleton";
import { fileUrl, getPages } from "@/lib/api";
import type { FileRef } from "@/lib/events";
import { fileKindLabel, shortKindLabel } from "@/lib/labels";
import { cn } from "@/lib/utils";
import { DownloadIcon, EyeIcon, ImageOffIcon } from "lucide-react";
import { type RefObject, useEffect, useRef, useState } from "react";

export type PagesState =
  | { status: "idle" | "loading" | "error"; pages: string[] }
  | { status: "ready"; pages: string[] };

/** Fetches a file's page images once the element scrolls into view (the server renders them on demand). */
export function usePages(user: string, session: string, file: FileRef, visible: boolean): PagesState {
  const [state, setState] = useState<PagesState>({ status: "idle", pages: [] });
  useEffect(() => {
    if (!visible) return;
    let live = true;
    setState((s) => (s.status === "ready" ? s : { status: "loading", pages: [] }));
    getPages(user, session, file.name, file.version).then(
      (pages) => live && setState({ status: "ready", pages }),
      () => live && setState({ status: "error", pages: [] }),
    );
    return () => {
      live = false;
    };
  }, [user, session, file.name, file.version, visible]);
  return state;
}

function useInView<T extends Element>(): [RefObject<T | null>, boolean] {
  const ref = useRef<T>(null);
  const [seen, setSeen] = useState(false);
  useEffect(() => {
    const el = ref.current;
    if (!el || seen) return;
    if (!("IntersectionObserver" in window)) {
      setSeen(true);
      return;
    }
    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((e) => e.isIntersecting)) {
          setSeen(true);
          observer.disconnect();
        }
      },
      { rootMargin: "200px" },
    );
    observer.observe(el);
    return () => observer.disconnect();
  }, [seen]);
  return [ref, seen];
}

/** A deck or workbook the agents saved: what it is, its first pages, and Preview / Download. */
export function FileCard({ user, session, file }: { user: string; session: string; file: FileRef }) {
  const [ref, visible] = useInView<HTMLDivElement>();
  const pages = usePages(user, session, file, visible);
  const [preview, setPreview] = useState<number | null>(null);
  const { Icon, tile, page } = FILE_STYLE[file.kind];
  const href = fileUrl(user, session, file.name);
  const count = pages.status === "ready" ? pages.pages.length : 0;
  const thumbs = pages.pages.slice(0, 3);

  return (
    <div ref={ref} className="overflow-hidden rounded-xl border bg-card shadow-soft animate-step-in">
      <div className="flex items-center gap-3 p-3">
        <div className={cn("grid size-10 shrink-0 place-items-center rounded-lg", tile)}>
          <Icon className="size-5" />
        </div>
        <div className="min-w-0 flex-1">
          <p className="line-clamp-2 text-sm font-medium [overflow-wrap:anywhere]" title={file.name}>
            {file.name}
          </p>
          <p className="text-xs text-muted-foreground">
            <span className="max-sm:hidden">{fileKindLabel(file.kind)}</span>
            <span className="sm:hidden">{shortKindLabel(file.kind)}</span> · v{file.version + 1}
            {count > 0 && ` · ${count} ${count === 1 ? page : `${page}s`}`}
          </p>
        </div>
        <div className="flex shrink-0 items-center gap-1.5">
          <Button
            variant="outline"
            size="sm"
            onClick={() => setPreview(0)}
            disabled={pages.status === "error"}
            aria-label={`Preview ${file.name}`}
          >
            <EyeIcon />
            <span className="max-sm:sr-only">Preview</span>
          </Button>
          <Button asChild size="sm" aria-label={`Download ${file.name}`}>
            <a href={href} download={file.name}>
              <DownloadIcon />
              <span className="max-sm:sr-only">Download</span>
            </a>
          </Button>
        </div>
      </div>

      <div className="border-t bg-muted/40 p-3">
        {pages.status === "error" ? (
          <p className="flex items-center gap-2 text-xs text-muted-foreground">
            <ImageOffIcon className="size-3.5" />
            The preview isn't available, but the file is ready to download.
          </p>
        ) : (
          <div className="grid grid-cols-3 gap-2">
            {pages.status !== "ready"
              ? [0, 1, 2].map((i) => <Skeleton key={i} className="aspect-video rounded-md" />)
              : thumbs.map((src, i) => (
                  <button
                    key={src}
                    type="button"
                    onClick={() => setPreview(i)}
                    aria-label={`Open ${page} ${i + 1} of ${count}`}
                    className="group relative aspect-video overflow-hidden rounded-md border bg-white outline-none transition hover:shadow-lift focus-visible:ring-[3px] focus-visible:ring-ring/45"
                  >
                    <img
                      src={src}
                      alt=""
                      loading="lazy"
                      className={cn(
                        "size-full transition-transform duration-300 group-hover:scale-[1.03]",
                        file.kind === "deck" ? "object-cover" : "object-contain p-1.5",
                      )}
                    />
                    {i === 2 && count > 3 && (
                      <span className="absolute inset-0 grid place-items-center bg-black/45 text-sm font-medium text-white backdrop-blur-[1px]">
                        +{count - 3}
                      </span>
                    )}
                  </button>
                ))}
          </div>
        )}
        {pages.status === "loading" && (
          <p className="mt-2 text-xs text-muted-foreground" aria-live="polite">
            Rendering the {page}s…
          </p>
        )}
      </div>

      {preview !== null && (
        <PreviewDialog
          open
          onOpenChange={(open) => !open && setPreview(null)}
          file={file}
          pages={pages.pages}
          loading={pages.status !== "ready"}
          start={preview}
          downloadUrl={href}
        />
      )}
    </div>
  );
}
