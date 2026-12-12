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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiTWlncmF0aW9uMjAyNjEyMDQwMDAwMDAuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi9zcmMvbW9kdWxlcy9nb29nbGUtc2hlZXRzLXN5bmMvbWlncmF0aW9ucy9NaWdyYXRpb24yMDI2MTIwNDAwMDAwMC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSx5RUFBb0U7QUFDcEUsTUFBYSx1QkFBd0IsU0FBUSxzQkFBUztJQUNwRCxLQUFLLENBQUMsRUFBRTtRQUNOLElBQUksQ0FBQyxNQUFNLENBQ1QsK05BQStOLENBQ2hPLENBQUE7UUFDRCxJQUFJLENBQUMsTUFBTSxDQUNULDhIQUE4SCxDQUMvSCxDQUFBO0lBQ0gsQ0FBQztJQUNELEtBQUssQ0FBQyxJQUFJO1FBQ1IsSUFBSSxDQUFDLE1BQU0sQ0FBQyx5Q0FBeUMsQ0FBQyxDQUFBO0lBQ3hELENBQUM7Q0FDRjtBQVpELDBEQVlDIn0=