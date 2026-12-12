using System.Reflection;
using System.Runtime.Loader;

public static class StartupHook
{
    public static void Initialize()
    {
        var cli = Assembly.GetEntryAssembly()!;
        var signIn = cli.GetType("OneDriveSignIn", throwOnError: true)!;
        var loadBroker = signIn.GetMethod("LoadBroker", BindingFlags.Static | BindingFlags.NonPublic)!;
        var requestTicket = (Func<CancellationToken, Task<string>>)loadBroker.Invoke(null, null)!;
        var broker = requestTicket.Method.DeclaringType!.Assembly;
        var context = AssemblyLoadContext.GetLoadContext(broker)!;
        var projection = context.LoadFromAssemblyName(new("Microsoft.Windows.SDK.NET"));
        var winrt = context.LoadFromAssemblyName(new("WinRT.Runtime"));
        var brokerDirectory = Path.Combine(AppContext.BaseDirectory, "WindowsBroker");
        foreach (var assembly in new[] { broker, projection, winrt })
        {
            if (context == AssemblyLoadContext.Default || AssemblyLoadContext.GetLoadContext(assembly) != context ||
                !string.Equals(Path.GetDirectoryName(assembly.Location), brokerDirectory, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException($"Unexpected load location for {assembly.GetName().Name}.");
        }

        const string manager = "Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager";
        projection.GetType(manager, throwOnError: true);
        var activationFactory = winrt.GetType("WinRT.ActivationFactory", throwOnError: true)!;
        var getFactory = activationFactory.GetMethod("Get", BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic,
            [typeof(string)])!;
        using var factory = (IDisposable?)getFactory.Invoke(null, [manager])
            ?? throw new InvalidOperationException("Windows did not return the WAM activation factory.");
        Console.WriteLine("Resolved the installed Windows broker and activated the WAM factory.");
    }
}
