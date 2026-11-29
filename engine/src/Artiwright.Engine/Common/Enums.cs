using DocumentFormat.OpenXml;

namespace Artiwright.Engine.Common;

/// <summary>Validates OOXML enumeration names (e.g. "roundRect", "sysDot") and rejects unknown values.</summary>
internal static class Enums
{
    /// <summary>Returns <paramref name="parsed"/> (built with the SDK's string constructor) if its name is valid.</summary>
    public static T Check<T>(T parsed, string what) where T : struct, IEnumValue
    {
        if (!parsed.IsValid)
        {
            throw new ArgumentException($"'{parsed.Value}' is not a valid {what} (ECMA-376).");
        }
        return parsed;
    }
}
