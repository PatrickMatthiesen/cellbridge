namespace CellBridge.Authentication;

public sealed class AuthenticationPageOptions
{
    public string ApplicationName { get; set; } = "CellBridge";

    /// <summary>Allow local password sign-in alongside any configured Microsoft sign-in.</summary>
    public bool EnablePasswordLogin { get; set; } = true;

    internal bool EntraLoginEnabled { get; set; }
}
