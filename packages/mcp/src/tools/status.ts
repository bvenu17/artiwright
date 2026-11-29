import { describeSetting } from "@artiwright/session";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { type ToolContext, json } from "./shared.js";

/** artiwright_status: the session's documents and the theme the app set for new ones. */
export function register(server: McpServer, ctx: ToolContext): void {
  const { where, configuredTheme, sessionOf } = ctx;
  server.registerTool(
    "artiwright_status",
    {
      title: "Session status",
      description:
        "Lists the session's documents with slide counts, versions, undo state, themes and published files, and the theme the app set for new documents.",
      inputSchema: { session: where.session },
    },
    async (a) => {
      const session = sessionOf(a);
      const status = session.status();
      const configured = configuredTheme(session.id, session.theme);
      return json(configured !== undefined ? { ...status, theme: describeSetting(configured) } : status);
    },
  );
}
