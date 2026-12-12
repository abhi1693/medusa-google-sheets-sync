"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Migration20261204010000 = void 0;
const migrations_1 = require("@medusajs/framework/mikro-orm/migrations");
class Migration20261204010000 extends migrations_1.Migration {
    async up() {
        this.addSql(`create table "sheet_sync_configuration" ("id" text primary key check ("id" = 'default'), "revision" integer not null, "data" jsonb not null, "created_at" timestamptz not null default now(), "updated_at" timestamptz not null default now(), "deleted_at" timestamptz null)`);
        this.addSql('create index "IDX_sheet_sync_configuration_deleted_at" on "sheet_sync_configuration" ("deleted_at") where "deleted_at" is null');
    }
    async down() {
        this.addSql('drop table if exists "sheet_sync_configuration"');
    }
}
exports.Migration20261204010000 = Migration20261204010000;
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiTWlncmF0aW9uMjAyNjEyMDQwMTAwMDAuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi9zcmMvbW9kdWxlcy9nb29nbGUtc2hlZXRzLXN5bmMvbWlncmF0aW9ucy9NaWdyYXRpb24yMDI2MTIwNDAxMDAwMC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSx5RUFBb0U7QUFDcEUsTUFBYSx1QkFBd0IsU0FBUSxzQkFBUztJQUNwRCxLQUFLLENBQUMsRUFBRTtRQUNOLElBQUksQ0FBQyxNQUFNLENBQ1QsK1FBQStRLENBQ2hSLENBQUE7UUFDRCxJQUFJLENBQUMsTUFBTSxDQUNULGdJQUFnSSxDQUNqSSxDQUFBO0lBQ0gsQ0FBQztJQUNELEtBQUssQ0FBQyxJQUFJO1FBQ1IsSUFBSSxDQUFDLE1BQU0sQ0FBQyxpREFBaUQsQ0FBQyxDQUFBO0lBQ2hFLENBQUM7Q0FDRjtBQVpELDBEQVlDIn0=