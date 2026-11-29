import { KEYS, readStore, writeStore } from "@/lib/storage";
import { useCallback, useEffect, useState } from "react";

export type Theme = "light" | "dark" | "system";

function savedTheme(): Theme {
  const value = readStore(KEYS.theme);
  return value === "light" || value === "dark" ? value : "system";
}

/** Light, dark or follow the system; saved per browser and applied as a class on <html>. */
export function useTheme(): [Theme, (theme: Theme) => void] {
  const [theme, setThemeState] = useState<Theme>(savedTheme);

  useEffect(() => {
    const media = window.matchMedia("(prefers-color-scheme: dark)");
    const apply = () => {
      const dark = theme === "dark" || (theme === "system" && media.matches);
      document.documentElement.classList.toggle("dark", dark);
      document.documentElement.style.colorScheme = dark ? "dark" : "light";
    };
    apply();
    if (theme !== "system") return;
    media.addEventListener("change", apply);
    return () => media.removeEventListener("change", apply);
  }, [theme]);

  const setTheme = useCallback((next: Theme) => {
    writeStore(KEYS.theme, next === "system" ? null : next);
    setThemeState(next);
  }, []);

  return [theme, setTheme];
}
