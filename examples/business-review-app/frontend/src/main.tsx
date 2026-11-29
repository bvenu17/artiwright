import "@fontsource-variable/inter/index.css";
import "./index.css";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import App from "./App";
import { KEYS, writeStore } from "./lib/storage";

// A link can open a given chat: ?user=…&session=… (and ?theme=light|dark|system). They're kept like
// the user's own choices, then taken out of the address bar.
const params = new URLSearchParams(window.location.search);
const linked: Array<[string, string]> = [
  ["user", KEYS.userId],
  ["session", KEYS.lastSession],
  ["theme", KEYS.theme],
];
for (const [param, key] of linked) {
  const value = params.get(param);
  if (value) writeStore(key, value);
}
if (linked.some(([param]) => params.has(param)))
  window.history.replaceState(null, "", window.location.pathname);

const root = document.getElementById("root");
if (!root) throw new Error("index.html has no #root element");

createRoot(root).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
