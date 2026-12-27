using System.Reflection;
using System.Runtime.Loader;

internal static class OneDriveSignIn
{
    private static readonly Lazy<Func<CancellationToken, Task<string>>> RequestTicket = new(LoadBroker);

    internal static async Task<string> GetTicketAsync(CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (!OperatingSystem.IsWindowsVersionAtLeast(10, 0, 19041))
            throw new SignInException("OneDrive sign-in through Windows Web Account Manager requires Windows 10 version 2004 or later.");

        try
        {
            var request = RequestTicket.Value;
            try { return await request(ct); }
            catch (InvalidOperationException error)
            {
                // The Windows broker maps platform errors to fixed, actionable messages.
                throw new SignInException(error.Message);
            }
        }
        catch (Exception error) when (error is not SignInException)
        {
            ct.ThrowIfCancellationRequested();
            throw new SignInException("The Windows Web Account Manager component could not be loaded. Check the CLI installation.");
        }
    }

    private static Func<CancellationToken, Task<string>> LoadBroker()
    {
        var path = Path.Combine(AppContext.BaseDirectory, "WindowsBroker", "CellBridge.Cli.Windows.dll");
        BrokerLoadContext context;
        try
        {
            context = new BrokerLoadContext(path);
        }
        catch (InvalidOperationException)
        {
            throw new SignInException("The Windows Web Account Manager component could not be loaded.");
        }

        var assembly = context.LoadFromAssemblyPath(path);
        var broker = assembly.GetType("CellBridge.Cli.Windows.OneDriveSignIn", throwOnError: true)!;
        var method = broker.GetMethod(nameof(GetTicketAsync), BindingFlags.Static | BindingFlags.NonPublic)
            ?? throw new MissingMethodException();
        return method.CreateDelegate<Func<CancellationToken, Task<string>>>();
    }

    private sealed class BrokerLoadContext(string path) : AssemblyLoadContext
    {
        private readonly AssemblyDependencyResolver _resolver = new(path);

        protected override Assembly? Load(AssemblyName assemblyName)
        {
            var path = _resolver.ResolveAssemblyToPath(assemblyName);
            return path is null ? null : LoadFromAssemblyPath(path);
        }
    }
}
