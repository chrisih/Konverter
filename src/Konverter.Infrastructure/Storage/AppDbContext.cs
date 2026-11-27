using Konverter.Core.Planning;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.Identity.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore;

namespace Konverter.Infrastructure.Storage;

public sealed class AppUser : IdentityUser;

public sealed class StoredPlan
{
    public bool IsTemplate { get; set; }
    public Guid Id { get; set; }
    public string Name { get; set; } = "";
    public DateOnly ServiceDate { get; set; }
    public long Revision { get; set; }
    public DateTimeOffset CreatedAtUtc { get; set; }
    public DateTimeOffset UpdatedAtUtc { get; set; }
    public string CreatedBy { get; set; } = "";
    public DateTimeOffset? ArchivedAtUtc { get; set; }
    public Guid? StreamTemplateVersionId { get; set; }
    public Guid? BeamerTemplateVersionId { get; set; }
    public List<StoredPlanItem> Items { get; set; } = [];
}

public sealed class StoredPlanItem
{
    public Guid Id { get; set; }
    public Guid PlanId { get; set; }
    public int Position { get; set; }
    public SlideKind Kind { get; set; }
    public ContentMode Mode { get; set; }
    public string Title { get; set; } = "";
    public string Content { get; set; } = "";
    public string Subtitle { get; set; } = "";
    public string Author { get; set; } = "";
    public string Copyright { get; set; } = "";
    public string SongSelection { get; set; } = "";
    public int? PsalmNumber { get; set; }
    public Guid? AssetVersionId { get; set; }
}

public sealed class AppDbContext(DbContextOptions<AppDbContext> options) : IdentityDbContext<AppUser>(options)
{
    public DbSet<StoredPlan> Plans => Set<StoredPlan>();
    public DbSet<StoredPlanItem> PlanItems => Set<StoredPlanItem>();
    public DbSet<StoredAssetVersion> AssetVersions => Set<StoredAssetVersion>();
    public DbSet<StoredRenderJob> RenderJobs => Set<StoredRenderJob>();
    public DbSet<StoredDropboxConnection> DropboxConnections => Set<StoredDropboxConnection>();
    public DbSet<StoredDropboxAsset> DropboxAssets => Set<StoredDropboxAsset>();

    protected override void OnModelCreating(ModelBuilder builder)
    {
        base.OnModelCreating(builder);
        builder.Entity<StoredDropboxAsset>().HasKey(a => new { a.FileId, a.Revision });
        builder.Entity<StoredDropboxAsset>().HasOne<StoredAssetVersion>().WithMany().HasForeignKey(a => a.AssetVersionId).OnDelete(DeleteBehavior.Restrict);
        builder.Entity<StoredRenderJob>().HasIndex(j => new { j.Status, j.CreatedAtUtcTicks });
        builder.Entity<StoredRenderJob>().HasMany(j => j.Assets).WithOne().HasForeignKey(a => a.RenderJobId).OnDelete(DeleteBehavior.Cascade);
        builder.Entity<StoredRenderJobAsset>().HasKey(a => new { a.RenderJobId, a.AssetVersionId });
        builder.Entity<StoredRenderJobAsset>().HasOne<StoredAssetVersion>().WithMany().HasForeignKey(a => a.AssetVersionId).OnDelete(DeleteBehavior.Restrict);
        builder.Entity<StoredPlan>().Property(p => p.Revision).IsConcurrencyToken();
        builder.Entity<StoredPlan>().Property(p => p.Name).HasMaxLength(200);
        builder.Entity<StoredPlan>().HasMany(p => p.Items).WithOne().HasForeignKey(i => i.PlanId).OnDelete(DeleteBehavior.Cascade);
        builder.Entity<StoredPlanItem>().HasIndex(i => new { i.PlanId, i.Position });
        builder.Entity<StoredAssetVersion>().HasIndex(a => a.LogicalAssetId);
        builder.Entity<StoredAssetVersion>().HasIndex(a => a.StorageKey).IsUnique();
        builder.Entity<StoredPlanItem>().HasOne<StoredAssetVersion>().WithMany().HasForeignKey(i => i.AssetVersionId).OnDelete(DeleteBehavior.Restrict);
        builder.Entity<StoredPlan>().HasOne<StoredAssetVersion>().WithMany().HasForeignKey(p => p.StreamTemplateVersionId).OnDelete(DeleteBehavior.Restrict);
        builder.Entity<StoredPlan>().HasOne<StoredAssetVersion>().WithMany().HasForeignKey(p => p.BeamerTemplateVersionId).OnDelete(DeleteBehavior.Restrict);
    }
}
