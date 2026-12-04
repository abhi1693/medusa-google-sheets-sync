import { Migration } from "@medusajs/framework/mikro-orm/migrations"
export class Migration20261204010000 extends Migration {
  async up() {
    this.addSql(
      `create table "sheet_sync_configuration" ("id" text primary key check ("id" = 'default'), "revision" integer not null, "data" jsonb not null, "created_at" timestamptz not null default now(), "updated_at" timestamptz not null default now(), "deleted_at" timestamptz null)`
    )
    this.addSql(
      'create index "IDX_sheet_sync_configuration_deleted_at" on "sheet_sync_configuration" ("deleted_at") where "deleted_at" is null'
    )
  }
  async down() {
    this.addSql('drop table if exists "sheet_sync_configuration"')
  }
}
