namespace CellBridge.Mcp.AspNetCore;

public sealed class CellBridgeMcpOptions
{
    public string BearerScheme { get; set; } = "Bearer";
    public string? AuthorizationPolicy { get; set; }
    public TimeSpan IdleSessionTimeout { get; set; } = TimeSpan.FromMinutes(15);
    public int MaxConcurrentSessionsPerActor { get; set; } = 8;
    public int MaxTotalSessions { get; set; } = 256;
    public int MaxReadCells { get; set; } = 1000;
    public long MaxWorkbookBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Combined admission budget for open and opening document sessions across all actors.</summary>
    public long MaxTotalSessionBytes { get; set; } = 8L * 1024 * 1024 * 1024;

    internal long PackageBytes => Math.Min(MaxWorkbookBytes, int.MaxValue);
    internal long GraphBytes => 4 * PackageBytes;
    internal long RevisionBytes => 8 * PackageBytes;
    internal long SessionBytes => PackageBytes + GraphBytes + RevisionBytes;

    public Uri? AuthorizationServer { get; set; }
    public IReadOnlyList<string> ScopesSupported { get; set; } = [];
    public bool MapRootProtectedResourceMetadata { get; set; }

    internal void Validate()
    {
        if (string.IsNullOrWhiteSpace(BearerScheme) || BearerScheme == McpBearerAuthentication.SchemeName ||
            AuthorizationPolicy is not null && string.IsNullOrWhiteSpace(AuthorizationPolicy))
            throw new ArgumentException("Configure a bearer authentication scheme and, optionally, a named authorization policy.");
        if (IdleSessionTimeout <= TimeSpan.Zero || IdleSessionTimeout.Ticks > long.MaxValue / McpTransportTimeProvider.Frequency ||
            MaxConcurrentSessionsPerActor <= 0 || MaxTotalSessions <= 0 || MaxReadCells <= 0 || MaxWorkbookBytes <= 0)
            throw new ArgumentOutOfRangeException(nameof(CellBridgeMcpOptions), "MCP limits must be positive and the idle timeout must fit the transport clock.");
        if (MaxTotalSessionBytes < SessionBytes)
            throw new ArgumentOutOfRangeException(nameof(MaxTotalSessionBytes),
                $"The MCP session budget must cover at least one document ({SessionBytes} bytes).");
        if (AuthorizationServer is { } issuer &&
            (!issuer.IsAbsoluteUri || issuer.Scheme != "https" || issuer.Host.Length == 0 || issuer.UserInfo.Length != 0 ||
                issuer.Query.Length != 0 || issuer.Fragment.Length != 0))
            throw new ArgumentException("The authorization server must be an HTTPS issuer URI.", nameof(AuthorizationServer));

        var scopes = ScopesSupported?.ToArray();
        if (scopes is null || scopes.Any(scope => string.IsNullOrEmpty(scope) ||
            scope.Any(c => c is not ('!' or (>= '#' and <= '[') or (>= ']' and <= '~')))))
            throw new ArgumentException("Configure nonempty OAuth scope tokens.", nameof(ScopesSupported));
        ScopesSupported = Array.AsReadOnly(scopes);
    }
}
