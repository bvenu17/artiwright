import { cn } from "@/lib/utils";

/** The Brightline mark: a rising line on a spruce tile. */
export function Logo({ className }: { className?: string }) {
  return (
    <svg viewBox="0 0 32 32" className={cn("size-8 shrink-0", className)} aria-hidden="true">
      <rect
        width="32"
        height="32"
        rx="8"
        className="fill-[oklch(0.43_0.08_168)] dark:fill-[oklch(0.5_0.09_168)]"
      />
      <path
        d="M8 21.5 13.5 16l3.5 3.5L24 12.5"
        fill="none"
        stroke="white"
        strokeWidth="2.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <circle cx="24" cy="12.5" r="2.2" fill="#9fe3c4" />
    </svg>
  );
}
