using System.Reflection;

namespace OfficeAgent.Rendering;

/// <summary>The renderer image published with each release.</summary>
public static class RendererImage
{
    /// <summary>The image repository, without a tag.</summary>
    public const string Repository = "ghcr.io/ilia-sokolov/officeagent-renderer";

    /// <summary>
    /// The image of this package's release: <see cref="Repository"/> tagged with the package
    /// version, so the worker speaks the same protocol as this host.
    /// </summary>
    public static string Default { get; } = Repository + ":" + PackageVersion();

    private static string PackageVersion()
    {
        var informational = typeof(RendererImage).Assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "latest";
        var plus = informational.IndexOf('+');
        return plus < 0 ? informational : informational[..plus];
    }
}
