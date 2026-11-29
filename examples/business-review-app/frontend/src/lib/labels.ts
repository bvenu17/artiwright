/** Plain-language names for the agents and their tools, as the activity timeline shows them. */

export type StepIcon =
  | "handoff"
  | "query"
  | "search"
  | "import"
  | "build"
  | "look"
  | "check"
  | "save"
  | "help"
  | "inspect"
  | "status"
  | "open"
  | "undo"
  | "redo"
  | "brief"
  | "note"
  | "tool";

interface ToolLabel {
  label: string;
  icon: StepIcon;
}

const TOOLS: Record<string, ToolLabel> = {
  query_data: { label: "Querying the data", icon: "query" },
  save_table: { label: "Preparing a table for the document", icon: "query" },
  search_notes: { label: "Searching the notes", icon: "search" },
  artiwright_import: { label: "Loading tables into the workbook", icon: "import" },
  artiwright_run: { label: "Building slides", icon: "build" },
  artiwright_render: { label: "Looking at the slides", icon: "look" },
  artiwright_lint: { label: "Checking for problems", icon: "check" },
  artiwright_inspect: { label: "Reading the document", icon: "inspect" },
  artiwright_finalize: { label: "Saving the file", icon: "save" },
  artiwright_help: { label: "Looking up a layout", icon: "help" },
  artiwright_status: { label: "Checking progress", icon: "status" },
  artiwright_open: { label: "Opening the document", icon: "open" },
  artiwright_undo: { label: "Undoing a change", icon: "undo" },
  artiwright_redo: { label: "Redoing a change", icon: "redo" },
};

const AGENTS: Record<string, string> = {
  assistant: "Assistant",
  analyst: "Analyst",
  brief_writer: "Brief writer",
  artiwright_agent: "Document builder",
  report_builder: "Report builder",
  editor: "Editor",
  user: "You",
};

/** "brief_writer" → "Brief writer"; unknown names are humanized the same way. */
export function agentName(author: string): string {
  return AGENTS[author] ?? humanize(author);
}

/** "Handed to the analyst". */
export function transferLabel(agent: string): string {
  return `Handed to the ${agentName(agent).toLowerCase()}`;
}

export function toolLabel(name: string): ToolLabel {
  return TOOLS[name] ?? { label: humanize(name.replace(/^artiwright_/, "")), icon: "tool" };
}

function humanize(name: string): string {
  const words = name.replace(/[_-]+/g, " ").trim();
  return words ? words[0].toUpperCase() + words.slice(1) : name;
}

/** What kind of file a name is, for its icon, color and description. */
export type FileKind = "deck" | "workbook" | "file";

export function fileKind(name: string): FileKind {
  const ext = name.split(".").pop()?.toLowerCase();
  if (ext === "pptx") return "deck";
  if (ext === "xlsx") return "workbook";
  return "file";
}

export function fileKindLabel(kind: FileKind): string {
  return kind === "deck" ? "PowerPoint deck" : kind === "workbook" ? "Excel workbook" : "File";
}

export function shortKindLabel(kind: FileKind): string {
  return kind === "deck" ? "Deck" : kind === "workbook" ? "Workbook" : "File";
}
