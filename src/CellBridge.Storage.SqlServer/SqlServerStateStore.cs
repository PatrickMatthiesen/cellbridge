using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.SqlServer;

/// <summary>Normalized document persistence with affected-document coordination and coherent reads.</summary>
public sealed partial class SqlServerStateStore
{
    private readonly DbContextOptions<SqlServerDocumentDbContext> options;
    private readonly StorageLimits? limits;
    private readonly IContentStore? validationContent;

    public SqlServerStateStore(DbContextOptions<SqlServerDocumentDbContext> options, StorageLimits? limits = null,
        IContentStore? validationContent = null)
    {
        this.options = SqlServerDocumentDatabase.Normalize(options);
        this.limits = limits;
        this.validationContent = validationContent;
        using var identityContext = new SqlServerDocumentDbContext(this.options);
        databaseIdentity = identityContext.Database.GetConnectionString() ?? "";
        repository = new(new SqlServerRepositoryDatabase(this.options), limits, validationContent);
    }
    private readonly string databaseIdentity;
    public bool Durable => repository.Durable;
    public bool Shared => repository.Shared;
    public Task InitializeAsync(CancellationToken cancellationToken = default) =>
        new SqlServerStorageMigrator(options, limits, validationContent).MigrateAsync(cancellationToken);
}
