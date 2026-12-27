using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Metadata;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed class RecordDiscussionRow
{
    public Guid WorkspaceId { get; set; }
    public Guid ListId { get; set; }
    public Guid RecordId { get; set; }
    public Guid ThreadId { get; set; }
    public long AnchorRevision { get; set; }
    public long Version { get; set; }
    public bool Resolved { get; set; }
    public int MessageCount { get; set; }
}

internal sealed class RecordDiscussionMessageRow
{
    public Guid WorkspaceId { get; set; }
    public Guid ListId { get; set; }
    public Guid RecordId { get; set; }
    public Guid ThreadId { get; set; }
    public Guid MessageId { get; set; }
    public int Ordinal { get; set; }
    public string Text { get; set; } = null!;
    public string? AuthorDisplayName { get; set; }
    public DateTimeOffset CreatedUtc { get; set; }
}

internal static class RecordDiscussionModel
{
    internal static void Configure(ModelBuilder modelBuilder)
    {
#if CELLBRIDGE_SQLSERVER
        const DeleteBehavior delete = DeleteBehavior.NoAction;
#else
        const DeleteBehavior delete = DeleteBehavior.Cascade;
#endif
        var thread = modelBuilder.Entity<RecordDiscussionRow>();
        thread.ToTable("record_discussions", table => table.HasCheckConstraint("record_discussions_valid",
            "anchor_revision > 0 AND version >= message_count AND message_count BETWEEN 1 AND 16"));
        thread.HasKey(x => new { x.WorkspaceId, x.ListId, x.RecordId, x.ThreadId }).HasName("record_discussions_pkey");
        thread.Property(x => x.Version).IsConcurrencyToken();
        // The lifetime identity survives soft deletion. The API separately checks the live row.
        thread.HasOne<RecordTombstoneRow>().WithMany().HasForeignKey(x => new { x.WorkspaceId, x.ListId, x.RecordId })
            .OnDelete(delete).HasConstraintName("record_discussions_identity_fk");

        var message = modelBuilder.Entity<RecordDiscussionMessageRow>();
        message.ToTable("record_discussion_messages", table => table.HasCheckConstraint("record_discussion_messages_valid",
            "ordinal BETWEEN 1 AND 16"));
        message.HasKey(x => new { x.WorkspaceId, x.ListId, x.RecordId, x.ThreadId, x.MessageId })
            .HasName("record_discussion_messages_pkey");
        message.HasIndex(x => new { x.WorkspaceId, x.ListId, x.RecordId, x.ThreadId, x.Ordinal }).IsUnique()
            .HasDatabaseName("record_discussion_messages_by_ordinal");
        message.Property(x => x.Text).HasMaxLength(EfListEngine.MaxDiscussionTextLength);
        message.Property(x => x.AuthorDisplayName).HasMaxLength(EfListEngine.MaxDiscussionAuthorLength);
        message.HasOne<RecordDiscussionRow>().WithMany().HasForeignKey(x => new { x.WorkspaceId, x.ListId, x.RecordId, x.ThreadId })
            .OnDelete(delete).HasConstraintName("record_discussion_messages_thread_fk");

        foreach (var property in thread.Metadata.GetProperties().Concat(message.Metadata.GetProperties()))
            property.SetColumnName(string.Concat(property.Name.Select((c, i) =>
                i > 0 && char.IsUpper(c) ? "_" + char.ToLowerInvariant(c) : char.ToLowerInvariant(c).ToString())));
    }
}
