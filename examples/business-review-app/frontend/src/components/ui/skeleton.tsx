import { cn } from "@/lib/utils";
import type { ComponentProps } from "react";

export function Skeleton({ className, ...props }: ComponentProps<"div">) {
  return <div className={cn("animate-shimmer rounded-md bg-muted", className)} aria-hidden {...props} />;
}
