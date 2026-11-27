using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace Konverter.Infrastructure.Storage.Migrations
{
    /// <inheritdoc />
    public partial class DropboxLibrary : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "DropboxAssets",
                columns: table => new
                {
                    FileId = table.Column<string>(type: "TEXT", nullable: false),
                    Revision = table.Column<string>(type: "TEXT", nullable: false),
                    AssetVersionId = table.Column<Guid>(type: "TEXT", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_DropboxAssets", x => new { x.FileId, x.Revision });
                    table.ForeignKey(
                        name: "FK_DropboxAssets_AssetVersions_AssetVersionId",
                        column: x => x.AssetVersionId,
                        principalTable: "AssetVersions",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.CreateTable(
                name: "DropboxConnections",
                columns: table => new
                {
                    Id = table.Column<int>(type: "INTEGER", nullable: false)
                        .Annotation("Sqlite:Autoincrement", true),
                    ProtectedRefreshToken = table.Column<string>(type: "TEXT", nullable: false),
                    ConnectedAtUtc = table.Column<DateTimeOffset>(type: "TEXT", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_DropboxConnections", x => x.Id);
                });

            migrationBuilder.CreateIndex(
                name: "IX_DropboxAssets_AssetVersionId",
                table: "DropboxAssets",
                column: "AssetVersionId");
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "DropboxAssets");

            migrationBuilder.DropTable(
                name: "DropboxConnections");
        }
    }
}
