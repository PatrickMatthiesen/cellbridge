using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Supplies authorized discovery properties for the experimental Office Collaboration Service.</summary>
public interface IOfficeCollaborationPropertiesProvider
{
    IReadOnlyCollection<string> PropertyNames { get; }

    /// <summary>Checks whether the caller can discover OCS for this document without issuing a ticket.</summary>
    ValueTask<bool> CanDiscoverAsync(DocumentHead document, CellBridgeActor actor, string publicBase,
        CancellationToken cancellationToken);

    /// <summary>Gets discovery properties for the eligible document and optionally issues a ticket.</summary>
    ValueTask<IReadOnlyDictionary<string, string>> GetPropertiesAsync(DocumentHead document, CellBridgeActor actor,
        string publicBase, bool includeAccessToken, CancellationToken cancellationToken);
}
