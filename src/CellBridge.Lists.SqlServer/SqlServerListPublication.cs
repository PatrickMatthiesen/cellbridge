using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.SqlServer;

internal sealed partial class EfListEngine
{
    private static long StoredRecordBytes(string json) => System.Text.Encoding.UTF8.GetByteCount(System.Text.Json.Nodes.JsonNode.Parse(json)!.ToJsonString());
    private static bool RequiresPublicationReadback => true;
    private static async Task ReloadPublicationAsync(ListDbContext db, CancellationToken ct, params object[] entities)
    {
        // Read a created record and its receipt together. A missing row on
        // either side invalidates the publication, as with separate reloads.
        if (entities is [RecordRow record, CreateReceiptRow receipt])
        {
            var stored = await (from claim in db.CreateReceipts.AsNoTracking()
                join row in db.Records.AsNoTracking()
                    on new { claim.WorkspaceId, claim.ListId, claim.RecordId }
                    equals new { row.WorkspaceId, row.ListId, row.RecordId }
                where claim.WorkspaceId == record.WorkspaceId && claim.ListId == record.ListId &&
                      claim.RecordId == record.RecordId
                select new { Record = row, Receipt = claim }).SingleOrDefaultAsync(ct) ?? throw InvalidStored();
            Refresh(record, stored.Record);
            Refresh(receipt, stored.Receipt);
            return;
        }

        foreach (var entity in entities)
        {
            if (db.Entry(entity).State == EntityState.Detached) throw InvalidStored();
            await db.Entry(entity).ReloadAsync(ct);
            if (db.Entry(entity).State == EntityState.Detached) throw InvalidStored();
        }

        void Refresh(object entity, object persisted)
        {
            var entry = db.Entry(entity);
            if (entry.State == EntityState.Detached) throw InvalidStored();
            entry.CurrentValues.SetValues(persisted);
            entry.OriginalValues.SetValues(persisted);
            entry.State = EntityState.Unchanged;
        }
    }
}
