"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Migration20261204020000 = void 0;
const migrations_1 = require("@medusajs/framework/mikro-orm/migrations");
class Migration20261204020000 extends migrations_1.Migration {
    async up() {
        this.addSql('create table "sheet_sync_edit" ("id" text primary key, "binding" text not null, "data" jsonb not null, "created_at" timestamptz not null default now(), "updated_at" timestamptz not null default now(), "deleted_at" timestamptz null)');
        this.addSql('create index "IDX_sheet_sync_edit_binding" on "sheet_sync_edit" ("binding") where "deleted_at" is null');
    }
    async down() {
        this.addSql('drop table if exists "sheet_sync_edit"');
    }
}
exports.Migration20261204020000 = Migration20261204020000;
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiTWlncmF0aW9uMjAyNjEyMDQwMjAwMDAuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uLy4uLy4uL3NyYy9tb2R1bGVzL2dvb2dsZS1zaGVldHMtc3luYy9taWdyYXRpb25zL01pZ3JhdGlvbjIwMjYxMjA0MDIwMDAwLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUFBLHlFQUFvRTtBQUNwRSw2QkFBcUMsU0FBUSxzQkFBUztJQUNwRCxLQUFLLENBQUMsRUFBRTtRQUNOLElBQUksQ0FBQyxNQUFNLENBQ1QseU9BQXlPLENBQzFPLENBQUE7UUFDRCxJQUFJLENBQUMsTUFBTSxDQUNULHdHQUF3RyxDQUN6RyxDQUFBO0lBQ0gsQ0FBQztJQUNELEtBQUssQ0FBQyxJQUFJO1FBQ1IsSUFBSSxDQUFDLE1BQU0sQ0FBQyx3Q0FBd0MsQ0FBQyxDQUFBO0lBQ3ZELENBQUM7Q0FDRiJ9