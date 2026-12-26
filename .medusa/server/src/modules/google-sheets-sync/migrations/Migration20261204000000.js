"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Migration20261204000000 = void 0;
const migrations_1 = require("@medusajs/framework/mikro-orm/migrations");
class Migration20261204000000 extends migrations_1.Migration {
    async up() {
        this.addSql('create table if not exists "sheet_sync_state" ("id" text primary key, "data" jsonb not null, "created_at" timestamptz not null default now(), "updated_at" timestamptz not null default now(), "deleted_at" timestamptz null)');
        this.addSql('create index if not exists "IDX_sheet_sync_state_deleted_at" on "sheet_sync_state" ("deleted_at") where "deleted_at" is null');
    }
    async down() {
        this.addSql('drop table if exists "sheet_sync_state"');
    }
}
exports.Migration20261204000000 = Migration20261204000000;
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiTWlncmF0aW9uMjAyNjEyMDQwMDAwMDAuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uLy4uLy4uL3NyYy9tb2R1bGVzL2dvb2dsZS1zaGVldHMtc3luYy9taWdyYXRpb25zL01pZ3JhdGlvbjIwMjYxMjA0MDAwMDAwLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUFBLHlFQUFvRTtBQUNwRSw2QkFBcUMsU0FBUSxzQkFBUztJQUNwRCxLQUFLLENBQUMsRUFBRTtRQUNOLElBQUksQ0FBQyxNQUFNLENBQ1QsK05BQStOLENBQ2hPLENBQUE7UUFDRCxJQUFJLENBQUMsTUFBTSxDQUNULDhIQUE4SCxDQUMvSCxDQUFBO0lBQ0gsQ0FBQztJQUNELEtBQUssQ0FBQyxJQUFJO1FBQ1IsSUFBSSxDQUFDLE1BQU0sQ0FBQyx5Q0FBeUMsQ0FBQyxDQUFBO0lBQ3hELENBQUM7Q0FDRiJ9