import { rehypeNumericColumns } from "@/lib/markdown";
import { cn } from "@/lib/utils";
import { type ComponentProps, memo } from "react";
import ReactMarkdown, { type Components } from "react-markdown";
import remarkGfm from "remark-gfm";

const components: Components = {
  table: ({ node: _node, ...props }: ComponentProps<"table"> & { node?: unknown }) => (
    <div className="table-wrap">
      <table {...props} />
    </div>
  ),
  a: ({ node: _node, ...props }: ComponentProps<"a"> & { node?: unknown }) => (
    <a target="_blank" rel="noreferrer noopener" {...props} />
  ),
};

const remarkPlugins = [remarkGfm];
const rehypePlugins = [rehypeNumericColumns];

/** The agents' Markdown, with GFM tables (numbers right-aligned). */
export const Markdown = memo(function Markdown({
  text,
  compact,
  className,
}: { text: string; compact?: boolean; className?: string }) {
  return (
    <div className={cn("markdown", compact && "compact", className)}>
      <ReactMarkdown remarkPlugins={remarkPlugins} rehypePlugins={rehypePlugins} components={components}>
        {text}
      </ReactMarkdown>
    </div>
  );
});
