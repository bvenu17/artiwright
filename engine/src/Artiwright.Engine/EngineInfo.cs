namespace Artiwright.Engine;

public static class EngineInfo
{
    /// <summary>Engine version: the same as packages/artiwright/package.json (scripts/check-versions.mjs).</summary>
    public const string Version = "0.13.19";

    /// <summary>Document schema version this engine reads and writes (proto/artiwright/v1).</summary>
    public const uint SchemaVersion = 1;
}
