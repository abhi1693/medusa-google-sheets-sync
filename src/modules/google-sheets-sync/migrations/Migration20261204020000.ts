import { Migration } from "@medusajs/framework/mikro-orm/migrations"
export class Migration20261204020000 extends Migration {
  async up() {
    this.addSql(
      'create table "sheet_sync_edit" ("id" text primary key, "binding" text not null, "data" jsonb not null, "created_at" timestamptz not null default now(), "updated_at" timestamptz not null default now(), "deleted_at" timestamptz null)'
    )
    this.addSql(
      'create index "IDX_sheet_sync_edit_binding" on "sheet_sync_edit" ("binding") where "deleted_at" is null'
    )
  }
  async down() {
    this.addSql('drop table if exists "sheet_sync_edit"')
  }
}
