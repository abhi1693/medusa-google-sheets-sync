import { Migration } from "@medusajs/framework/mikro-orm/migrations"
export class Migration20261204000000 extends Migration {
  async up(): Promise<void> {
    this.addSql(
      'create table if not exists "sheet_sync_state" ("id" text primary key, "data" jsonb not null, "created_at" timestamptz not null default now(), "updated_at" timestamptz not null default now(), "deleted_at" timestamptz null)'
    )
    this.addSql(
      'create index if not exists "IDX_sheet_sync_state_deleted_at" on "sheet_sync_state" ("deleted_at") where "deleted_at" is null'
    )
  }
  async down(): Promise<void> {
    this.addSql('drop table if exists "sheet_sync_state"')
  }
}
