"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.statusColorRequests = statusColorRequests;
const columns_1 = require("./columns");
const marker = 'N("medusa-google-sheets-sync:colors:v1")=0';
const green = { red: 0.81, green: 0.95, blue: 0.85 };
const amber = { red: 1, green: 0.93, blue: 0.72 };
const red = { red: 1, green: 0.82, blue: 0.82 };
// Mark each custom formula so switching this option off or remapping a
// column only removes rules created by the plugin.
function statusColorRequests(sheetId, indexes, status, enabled, existing = []) {
    const message = "$" + (0, columns_1.columnLetter)(status) + "2";
    const match = (pattern) => "REGEXMATCH(" + message + ',"' + pattern + '")';
    const rules = [];
    function add(column, color, condition) {
        const ref = "$" + (0, columns_1.columnLetter)(column) + "2";
        rules.push({
            column,
            color,
            formula: "=AND(" + marker + ",LEN(" + ref + ")>0," + condition + ")",
        });
    }
    if (enabled) {
        for (const [label, column] of [
            ["Price", indexes[1]],
            ["Quantity", indexes[2]],
        ]) {
            add(column, red, match("^Failed|" + label + " failed"));
            add(column, amber, match("^Pending sync|" + label + " differs"));
            add(column, green, match("^Exported to sheet|" + label + " synced"));
        }
        const failed = match("(?i)failed");
        const synced = match(" synced|^Exported to sheet");
        add(status, amber, "OR(" +
            match("^Pending sync| differs") +
            ",AND(" +
            failed +
            "," +
            synced +
            "))");
        add(status, red, failed);
        add(status, green, synced);
    }
    const owned = existing.flatMap((rule, index) => {
        const formula = rule.booleanRule?.condition?.values?.[0]?.userEnteredValue;
        return formula?.startsWith("=AND(" + marker + ",")
            ? [{ index, formula, range: rule.ranges?.[0] }]
            : [];
    });
    if (owned.length === rules.length &&
        owned.every(({ formula, range }, i) => formula === rules[i].formula &&
            (range?.startColumnIndex ?? 0) === rules[i].column &&
            range?.endColumnIndex === rules[i].column + 1 &&
            range.startRowIndex === 1))
        return [];
    return [
        ...owned.reverse().map(({ index }) => ({
            deleteConditionalFormatRule: { sheetId, index },
        })),
        ...rules.map(({ column, formula, color }, index) => ({
            addConditionalFormatRule: {
                index,
                rule: {
                    ranges: [
                        {
                            sheetId,
                            startRowIndex: 1,
                            startColumnIndex: column,
                            endColumnIndex: column + 1,
                        },
                    ],
                    booleanRule: {
                        condition: {
                            type: "CUSTOM_FORMULA",
                            values: [{ userEnteredValue: formula }],
                        },
                        format: { backgroundColor: color },
                    },
                },
            },
        })),
    ];
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic3RhdHVzLWNvbG9ycy5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3N0YXR1cy1jb2xvcnMudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7QUFpQkEsa0RBd0ZDO0FBekdELHVDQUF3QztBQVV4QyxNQUFNLE1BQU0sR0FBRyw0Q0FBNEMsQ0FBQTtBQUMzRCxNQUFNLEtBQUssR0FBRyxFQUFFLEdBQUcsRUFBRSxJQUFJLEVBQUUsS0FBSyxFQUFFLElBQUksRUFBRSxJQUFJLEVBQUUsSUFBSSxFQUFFLENBQUE7QUFDcEQsTUFBTSxLQUFLLEdBQUcsRUFBRSxHQUFHLEVBQUUsQ0FBQyxFQUFFLEtBQUssRUFBRSxJQUFJLEVBQUUsSUFBSSxFQUFFLElBQUksRUFBRSxDQUFBO0FBQ2pELE1BQU0sR0FBRyxHQUFHLEVBQUUsR0FBRyxFQUFFLENBQUMsRUFBRSxLQUFLLEVBQUUsSUFBSSxFQUFFLElBQUksRUFBRSxJQUFJLEVBQUUsQ0FBQTtBQUUvQyx1RUFBdUU7QUFDdkUsbURBQW1EO0FBQ25ELFNBQWdCLG1CQUFtQixDQUNqQyxPQUFlLEVBQ2YsT0FBaUIsRUFDakIsTUFBYyxFQUNkLE9BQWdCLEVBQ2hCLFdBQTJCLEVBQUU7SUFFN0IsTUFBTSxPQUFPLEdBQUcsR0FBRyxHQUFHLElBQUEsc0JBQVksRUFBQyxNQUFNLENBQUMsR0FBRyxHQUFHLENBQUE7SUFDaEQsTUFBTSxLQUFLLEdBQUcsQ0FBQyxPQUFlLEVBQUUsRUFBRSxDQUNoQyxhQUFhLEdBQUcsT0FBTyxHQUFHLElBQUksR0FBRyxPQUFPLEdBQUcsSUFBSSxDQUFBO0lBQ2pELE1BQU0sS0FBSyxHQUErRCxFQUFFLENBQUE7SUFDNUUsU0FBUyxHQUFHLENBQUMsTUFBYyxFQUFFLEtBQW1CLEVBQUUsU0FBaUI7UUFDakUsTUFBTSxHQUFHLEdBQUcsR0FBRyxHQUFHLElBQUEsc0JBQVksRUFBQyxNQUFNLENBQUMsR0FBRyxHQUFHLENBQUE7UUFDNUMsS0FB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