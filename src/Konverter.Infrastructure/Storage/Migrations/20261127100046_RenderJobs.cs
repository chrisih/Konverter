using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace Konverter.Infrastructure.Storage.Migrations
{
    /// <inheritdoc />
    public partial class RenderJobs : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "RenderJobs",
                columns: table => new
                {
                    Id = table.Column<Guid>(type: "TEXT", nullable: false),
                    PlanId = table.Column<Guid>(type: "TEXT", nullable: false),
                    PlanName = table.Column<string>(type: "TEXT", nullable: false),
                    PlanRevision = table.Column<long>(type: "INTEGER", nullable: false),
                    RequestedBy = table.Column<string>(type: "TEXT", nullable: false),
                    CreatedAtUtcTicks = table.Column<long>(type: "INTEGER", nullable: false),
                    Status = table.Column<int>(type: "INTEGER", nullable: false),
                    CancellationRequested = table.Column<bool>(type: "INTEGER", nullable: false),
                    Attempt = table.Column<int>(type: "INTEGER", nullable: false),
                    LeaseToken = table.Column<Guid>(type: "TEXT", nullable: true),
                    LeaseExpiresAtUtcTicks = table.Column<long>(type: "INTEGER", nullable: true),
                    FinishedAtUtcTicks = table.Column<long>(type: "INTEGER", nullable: true),
                    Error = table.Column<string>(type: "TEXT", nullable: true),
                    SnapshotJson = table.Column<string>(type: "TEXT", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_RenderJobs", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "StoredRenderJobAsset",
                columns: table => new
                {
                    RenderJobId = table.Column<Guid>(type: "TEXT", nullable: false),
                    AssetVersionId = table.Column<Guid>(type: "TEXT", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_StoredRenderJobAsset", x => new { x.RenderJobId, x.AssetVersionId });
                    table.ForeignKey(
                        name: "FK_StoredRenderJobAsset_AssetVersions_AssetVersionId",
                        column: x => x.AssetVersionId,
                        principalTable: "AssetVersions",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                    table.ForeignKey(
                        name: "FK_StoredRenderJobAsset_RenderJobs_RenderJobId",
                        column: x => x.RenderJobId,
                        principalTable: "RenderJobs",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Cascade);
                });

            migrationBuilder.CreateIndex(
                name: "IX_RenderJobs_Status_CreatedAtUtcTicks",
                table: "RenderJobs",
                columns: new[] { "Status", "CreatedAtUtcTicks" });

            migrationBuilder.CreateIndex(
                name: "IX_StoredRenderJobAsset_AssetVersionId",
                table: "StoredRenderJobAsset",
                column: "AssetVersionId");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "StoredRenderJobAsset");

            migrationBuilder.DropTable(
                name: "RenderJobs");
        }
    }
}
