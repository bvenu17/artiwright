import { helpCatalog } from "@artiwright/presentation";

// The dotted name before "is not a function": "deck.slides.find", or "move" after "add(...)."
const NOT_A_FUNCTION = /([A-Za-z_$][\w$]*(?:\.[A-Za-z_$][\w$]*)*) is not a function/;
const READING_UNDEFINED = /Cannot read properties of (?:undefined|null) \(reading '([^']+)'\)/;
// Array and promise methods: the mistake is the value, not a missing call.
const BUILT_IN = new Set([
  "map",
  "forEach",
  "filter",
  "find",
  "push",
  "slice",
  "join",
  "then",
  "toString",
  "reduce",
]);
// Names many objects have, so a match elsewhere says nothing about the object the code had.
const GENERIC = new Set(["get", "set", "add", "remove", "update", "has", "list", "items"]);

/**
 * A hint for an error from agent code: for a call that doesn't exist (`deck.slides.find is not a
 * function`), what that object does have, or where a call of that name exists; for a read of
 * undefined, the usual cause. Undefined when there's nothing useful to add.
 */
export function hintFor(message: string): string | undefined {
  const missing = message.match(NOT_A_FUNCTION);
  if (missing) {
    const dotted = (missing[1] ?? "").split(".");
    const name = dotted.pop() ?? "";
    const receiver = dotted.join(".");
    const catalog = helpCatalog().filter((e) => e.kind === "method");
    const members = [
      ...new Set(
        catalog
          .filter((e) => e.path.startsWith(`${receiver}.`))
          .map((e) => e.path.slice(receiver.length + 1).split(".")[0]),
      ),
    ];
    if (receiver && members.length)
      return `${receiver} has ${members.map((m) => `${m}()`).join(", ")}; help("${receiver}") shows them.`;
    const paths = catalog.filter((e) => e.path.split(".").pop() === name).map((e) => e.path);
    if (BUILT_IN.has(name) || GENERIC.has(name) || paths.length === 0 || paths.length > 3) return undefined;
    return `${name}() is ${paths.map((p) => `\`${p}\``).join(" or ")}; help("${paths[0]}") shows how to call it.`;
  }
  const read = message.match(READING_UNDEFINED);
  if (read)
    return `The value before .${read[1]} is undefined: usually a slide, element or item that wasn't found. Get slides with deck.slides.get(id or position, 0 first) and elements with deck.resolve(id); both say what exists when the lookup fails.`;
  return undefined;
}
