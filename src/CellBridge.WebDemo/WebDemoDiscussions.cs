using System.Security.Cryptography;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.Editors.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.WebDemo;

internal static class WebDemoDiscussions
{
    internal static void AddWebDemoDiscussions(this WebApplicationBuilder builder)
    {
        var settings = builder.Configuration.GetSection("EditorDiscussions");
        var multipleInstances = builder.Configuration.GetValue("Storage:MultipleInstances", false);
        if (!settings.GetValue("Enabled", !multipleInstances)) return;
        var root = settings["Root"];
        if (string.IsNullOrWhiteSpace(root))
        {
            if (multipleInstances)
                throw new InvalidOperationException("Set EditorDiscussions:Root to a shared private directory.");
            var applicationData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (string.IsNullOrEmpty(applicationData))
                throw new InvalidOperationException("Set EditorDiscussions:Root to a private directory.");
            var app = Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(builder.Environment.ContentRootPath)));
            root = Path.Combine(applicationData, "CellBridge", "WebDemo", "discussions", app);
        }

        var privateRoot = Path.TrimEndingDirectorySeparator(Path.GetFullPath(root, builder.Environment.ContentRootPath));
        var webRoot = builder.Environment.WebRootPath ?? Path.Combine(builder.Environment.ContentRootPath, "wwwroot");
        builder.Services.AddSingleton(new DiscussionStorageDirectory(privateRoot, webRoot));
        builder.Services.AddCellBridgeEditorDiscussions<FileEditorDiscussionStore>();
        builder.Services.AddScoped<IEditorDiscussionDirectory, WebDemoDiscussionDirectory>();
        if (settings.GetValue("AllowReadersToPost", false))
            builder.Services.AddScoped<IEditorDiscussionReaderPolicy, WebDemoDiscussionReaderPolicy>();
    }

    private sealed class WebDemoDiscussionDirectory(ICellBridgeSharingRecipientResolver recipients) : IEditorDiscussionDirectory
    {
        public async ValueTask<IReadOnlyList<SubjectIdentity>> ListCandidatesAsync(DocumentHead document, CellBridgeActor actor,
            int limit, CancellationToken cancellationToken)
        {
            IEnumerable<string> owner = document.Security.Owner is { } value ? [value] : [];
            var subjects = owner.Concat(document.Security.Grants.Keys.Order(StringComparer.Ordinal))
                .Distinct(StringComparer.Ordinal).Where(subject => document.Security.AccessFor(subject).HasFlag(DocumentAccess.Read));
            var result = new List<SubjectIdentity>();
            foreach (var subject in subjects.Take(limit))
            {
                if (await recipients.ResolveAsync(subject, cancellationToken) is { IsActive: true } recipient &&
                    StringComparer.Ordinal.Equals(recipient.Subject, subject))
                    result.Add(new(recipient.Subject, recipient.Login, recipient.DisplayName));
            }
            return result;
        }
    }

    private sealed class WebDemoDiscussionReaderPolicy : IEditorDiscussionReaderPolicy
    {
        public ValueTask<bool> CanPostAsync(DocumentHead document, CellBridgeActor actor, CancellationToken cancellationToken) =>
            ValueTask.FromResult(document.Security.AccessFor(actor.Identity.Subject).HasFlag(DocumentAccess.Read));
    }
}
