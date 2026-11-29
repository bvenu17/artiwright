import { readFileSync } from "node:fs";
import { join } from "node:path";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { skillFiles, skillsDir } from "../skills.js";

/** The skill pack as resources and a prompt, for clients that load them. */
export function register(server: McpServer): void {
  let files: string[] = [];
  try {
    files = skillFiles();
  } catch {
    files = [];
  }
  for (const file of files) {
    const uri = `artiwright://skills/${file}`;
    server.registerResource(
      file,
      uri,
      { title: file, description: `Artiwright skill pack: ${file}`, mimeType: "text/markdown" },
      async () => ({
        contents: [{ uri, mimeType: "text/markdown", text: readFileSync(join(skillsDir(), file), "utf8") }],
      }),
    );
  }
  for (const [pack, prompt, title] of [
    ["artiwright-presentations", "presentations", "Make a presentation"],
    ["artiwright-spreadsheets", "spreadsheets", "Make a workbook"],
  ] as const) {
    if (!files.includes(`${pack}/SKILL.md`)) continue;
    server.registerPrompt(
      prompt,
      { title, description: `The Artiwright ${prompt} skill: how to plan, build, check and publish.` },
      () => ({
        messages: [
          {
            role: "user",
            content: { type: "text", text: readFileSync(join(skillsDir(), pack, "SKILL.md"), "utf8") },
          },
        ],
      }),
    );
  }
}
