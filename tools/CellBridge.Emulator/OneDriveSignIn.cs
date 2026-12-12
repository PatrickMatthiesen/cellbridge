#if WINDOWS
using Windows.Security.Authentication.Web.Core;
#endif

internal static class OneDriveSignIn
{
#if WINDOWS
    internal static async Task<string> GetTicketAsync(CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();

        WebTokenRequestStatus status;
        int responseCount = 0;
        string? ticket = null;
        try
        {
            var provider = await WebAuthenticationCoreManager
                .FindAccountProviderAsync("https://login.microsoft.com", "consumers").AsTask(ct);
            ct.ThrowIfCancellationRequested();

            WebTokenRequestResult? result = null;
            if (provider is not null)
            {
                var request = new WebTokenRequest(provider, "service::ssl.live.com::MBI_SSL", "none");
                result = await WebAuthenticationCoreManager.GetTokenSilentlyAsync(request).AsTask(ct);
            }

            status = result?.ResponseStatus ?? WebTokenRequestStatus.AccountProviderNotAvailable;
            if (result is not null && status == WebTokenRequestStatus.Success)
            {
                var responses = result.ResponseData;
                responseCount = responses.Count;
                if (responseCount == 1)
                    ticket = responses[0].Token;
            }
        }
        catch (Exception)
        {
            ct.ThrowIfCancellationRequested();
            throw new InvalidOperationException("Windows Web Account Manager could not complete OneDrive sign-in.");
        }

        ct.ThrowIfCancellationRequested();
        return status switch
        {
            WebTokenRequestStatus.Success when responseCount > 1 =>
                throw new InvalidOperationException("Windows returned multiple OneDrive sign-in results."),
            WebTokenRequestStatus.Success when !string.IsNullOrWhiteSpace(ticket) => ticket,
            WebTokenRequestStatus.Success =>
                throw new InvalidOperationException("Windows returned no OneDrive sign-in ticket."),
            WebTokenRequestStatus.AccountProviderNotAvailable =>
                throw new InvalidOperationException("The Windows Microsoft account provider is unavailable."),
            WebTokenRequestStatus.UserInteractionRequired or WebTokenRequestStatus.UserCancel
                or WebTokenRequestStatus.AccountSwitch =>
                throw new InvalidOperationException("OneDrive sign-in requires interaction with your Windows Microsoft account."),
            _ => throw new InvalidOperationException("Windows Web Account Manager could not complete OneDrive sign-in.")
        };
    }
#else
    internal static Task<string> GetTicketAsync(CancellationToken ct) =>
        throw new InvalidOperationException("Windows OneDrive sign-in requires a Windows build of CellBridge.Emulator.");
#endif
}
