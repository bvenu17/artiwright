/**
 * Node module hook registered by the CLI: lets a script anywhere on disk `import "artiwright"`
 * (and the JSX runtime) without installing it next to the script.
 */
let map: Record<string, string> = {};

export function initialize(data: { map: Record<string, string> }): void {
  map = data.map;
}

export async function resolve(
  specifier: string,
  context: unknown,
  next: (specifier: string, context: unknown) => Promise<unknown>,
): Promise<unknown> {
  const url = map[specifier];
  if (url) return { url, shortCircuit: true };
  return next(specifier, context);
}
