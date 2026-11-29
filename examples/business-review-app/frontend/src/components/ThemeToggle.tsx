import { Tooltip } from "@/components/ui/tooltip";
import type { Theme } from "@/hooks/useTheme";
import { cn } from "@/lib/utils";
import { MonitorIcon, MoonIcon, SunIcon } from "lucide-react";
import { useId } from "react";

const OPTIONS = [
  { value: "light", label: "Light", Icon: SunIcon },
  { value: "dark", label: "Dark", Icon: MoonIcon },
  { value: "system", label: "System", Icon: MonitorIcon },
] as const;

/** Light, dark or system: a native radio group (arrow keys move between options), drawn as icons. */
export function ThemeToggle({ theme, onChange }: { theme: Theme; onChange: (theme: Theme) => void }) {
  // The sidebar can be on the page twice (desktop and the mobile drawer), so each group gets its own name.
  const name = useId();
  return (
    <fieldset className="inline-flex items-center gap-0.5 rounded-lg border bg-background p-0.5">
      <legend className="sr-only">Theme</legend>
      {OPTIONS.map(({ value, label, Icon }) => (
        <Tooltip key={value} label={label} side="top">
          <label
            className={cn(
              "grid size-7 cursor-pointer place-items-center rounded-md text-muted-foreground transition-colors hover:text-foreground has-[:focus-visible]:ring-[3px] has-[:focus-visible]:ring-ring/45",
              theme === value && "bg-secondary text-foreground shadow-soft",
            )}
          >
            <input
              type="radio"
              name={name}
              value={value}
              checked={theme === value}
              onChange={() => onChange(value)}
              aria-label={`${label} theme`}
              className="sr-only"
            />
            <Icon className="size-3.5" aria-hidden="true" />
          </label>
        </Tooltip>
      ))}
    </fieldset>
  );
}
