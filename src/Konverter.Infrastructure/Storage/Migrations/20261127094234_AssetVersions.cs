using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace Konverter.Infrastructure.Storage.Migrations
{
    /// <inheritdoc />
    public partial class AssetVersions : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.AddColumn<Guid>(
                name: "BeamerTemplateVersionId",
                table: "Plans",
                type: "TEXT",
                nullable: true);

            migrationBuilder.AddColumn<Guid>(
                name: "StreamTemplateVersionId",
                table: "Plans",
                type: "TEXT",
                nullable: true);

            migrationBuilder.CreateTable(
                name: "AssetVersions",
                columns: table => new
                {
                    Id = table.Column<Guid>(type: "TEXT", nullable: false),
                    LogicalAssetId = table.Column<Guid>(type: "TEXT", nullable: false),
                    OriginalName = table.Column<string>(type: "TEXT", nullable: false),
                    Kind = table.Column<int>(type: "INTEGER", nullable: false),
                    MediaType = table.Column<string>(type: "TEXT", nullable: false),
                    ByteLength = table.Column<long>(type: "INTEGER", nullable: false),
                    SHA256 = table.Column<string>(type: "TEXT", nullable: false),
                    StorageKey = table.Column<string>(type: "TEXT", nullable: false),
                    CreatedAtUtcTicks = table.Column<long>(type: "INTEGER", nullable: false),
                    TemplateJson = table.Column<string>(type: "TEXT", nullable: true)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_AssetVersions", x => x.Id);
                });

            migrationBuilder.CreateIndex(
                name: "IX_Plans_BeamerTemplateVersionId",
                table: "Plans",
                column: "BeamerTemplateVersionId");

            migrationBuilder.CreateIndex(
                name: "IX_Plans_StreamTemplateVersionId",
                table: "Plans",
                column: "StreamTemplateVersionId");

            migrationBuilder.CreateIndex(
                name: "IX_PlanItems_AssetVersionId",
                table: "PlanItems",
                column: "AssetVersionId");

            migrationBuilder.CreateIndex(
                name: "IX_AssetVersions_LogicalAssetId",
                table: "AssetVersions",
                column: "LogicalAssetId");

            migrationBuilder.CreateIndex(
                name: "IX_AssetVersions_StorageKey",
                table: "AssetVersions",
                column: "StorageKey",
                unique: true);

            migrationBuilder.AddForeignKey(
                name: "FK_PlanItems_AssetVersions_AssetVersionId",
                table: "PlanItems",
                column: "AssetVersionId",
                principalTable: "AssetVersions",
                principalColumn: "Id",
                onDelete: ReferentialAction.Restrict);

            migrationBuilder.AddForeignKey(
                name: "FK_Plans_AssetVersions_BeamerTemplateVersionId",
                table: "Plans",
                column: "BeamerTemplateVersionId",
                principalTable: "AssetVersions",
                principalColumn: "Id",
                onDelete: ReferentialAction.Restrict);

            migrationBuilder.AddForeignKey(
                name: "FK_Plans_AssetVersions_StreamTemplateVersionId",
                table: "Plans",
                column: "StreamTemplateVersionId",
                principalTable: "AssetVersions",
                principalColumn: "Id",
                onDelete: ReferentialAction.Restrict);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropForeignKey(
                name: "FK_PlanItems_AssetVersions_AssetVersionId",
                table: "PlanItems");

            migrationBuilder.DropForeignKey(
                name: "FK_Plans_AssetVersions_BeamerTemplateVersionId",
                table: "Plans");

            migrationBuilder.DropForeignKey(
                name: "FK_Plans_AssetVersions_StreamTemplateVersionId",
                table: "Plans");

            migrationBuilder.DropTable(
                name: "AssetVersions");

            migrationBuilder.DropIndex(
                name: "IX_Plans_BeamerTemplateVersionId",
                table: "Plans");

            migrationBuilder.DropIndex(
                name: "IX_Plans_StreamTemplateVersionId",
                table: "Plans");

            migrationBuilder.DropIndex(
                name: "IX_PlanItems_AssetVersionId",
                table: "PlanItems");

            migrationBuilder.DropColumn(
                name: "BeamerTemplateVersionId",
                table: "Plans");

            migrationBuilder.DropColumn(
                name: "StreamTemplateVersionId",
                table: "Plans");
        }
    }
}
