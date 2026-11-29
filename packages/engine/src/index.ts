/**
 * Loader for Artiwright.Engine (.NET WASM). The WASM assets are produced by
 * `dotnet publish engine/src/Artiwright.Engine.Wasm` and copied to ./wasm (pnpm engine:wasm).
 */

export interface EngineExports {
  Version(): string;
  Validate(file: Uint8Array, kind: "presentation" | "spreadsheet"): string;
  WritePptx(documentProto: Uint8Array): Uint8Array;
  WriteXlsx(documentProto: Uint8Array): Uint8Array;
  /** .pptx or .potx bytes → Document protobuf bytes, every object marked with where it came from. */
  ReadPptx(file: Uint8Array): Uint8Array;
  /** The source .pptx and an edited Document read from it → the source with the edits saved in. */
  UpdatePptx(source: Uint8Array, documentProto: Uint8Array): Uint8Array;
  /** .xlsx or .xltx bytes → Document protobuf bytes (a workbook), each sheet marked with its part. */
  ReadXlsx(file: Uint8Array): Uint8Array;
  /** The source .xlsx and an edited workbook read from it → the source with the edits saved in. */
  UpdateXlsx(source: Uint8Array, documentProto: Uint8Array): Uint8Array;
  /** JSON PackageSummary: slides, creation ids, charts and problems, read back from a .pptx. */
  Summarize(file: Uint8Array): string;
}

export class EngineNotBuiltError extends Error {
  constructor(cause?: unknown) {
    super(
      "Artiwright engine WASM assets were not found. Build them with " +
        "`pnpm engine:wasm` (needs .NET 10 and the wasm-tools workload).",
      { cause },
    );
    this.name = "EngineNotBuiltError";
  }
}

let enginePromise: Promise<EngineExports> | undefined;

/** Boots the .NET runtime once per process and returns the exported engine calls. */
export function loadEngine(): Promise<EngineExports> {
  enginePromise ??= boot();
  return enginePromise;
}

async function boot(): Promise<EngineExports> {
  const runtimeUrl = new URL("../wasm/_framework/dotnet.js", import.meta.url).href;
  let dotnetModule: { dotnet: DotnetHostBuilder };
  try {
    dotnetModule = (await import(runtimeUrl)) as { dotnet: DotnetHostBuilder };
  } catch (err) {
    enginePromise = undefined;
    throw new EngineNotBuiltError(err);
  }
  let builder = dotnetModule.dotnet;
  // For performance experiments: pass Mono GC settings through, e.g. ARTIWRIGHT_MONO_GC_PARAMS=nursery-size=32m.
  const gc = globalThis.process?.env?.ARTIWRIGHT_MONO_GC_PARAMS;
  if (gc) builder = builder.withEnvironmentVariable("MONO_GC_PARAMS", gc);
  const runtime = await builder.create();
  const assemblyExports = (await runtime.getAssemblyExports("Artiwright.Engine.Wasm.dll")) as {
    Artiwright: { Engine: { Wasm: { EngineExports: EngineExports } } };
  };
  return assemblyExports.Artiwright.Engine.Wasm.EngineExports;
}

interface DotnetHostBuilder {
  withEnvironmentVariable(name: string, value: string): DotnetHostBuilder;
  create(): Promise<{ getAssemblyExports(assemblyName: string): Promise<unknown> }>;
}

export {
  type Engine,
  type EnginePoolOptions,
  createEnginePool,
  getEngine,
  inlineEngine,
  setEngine,
} from "./pool.js";
