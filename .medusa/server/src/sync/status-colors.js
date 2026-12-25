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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic3RhdHVzLWNvbG9ycy5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvc3RhdHVzLWNvbG9ycy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSx1Q0FBd0M7QUFVeEMsTUFBTSxNQUFNLEdBQUcsNENBQTRDLENBQUE7QUFDM0QsTUFBTSxLQUFLLEdBQUcsRUFBRSxHQUFHLEVBQUUsSUFBSSxFQUFFLEtBQUssRUFBRSxJQUFJLEVBQUUsSUFBSSxFQUFFLElBQUksRUFBRSxDQUFBO0FBQ3BELE1BQU0sS0FBSyxHQUFHLEVBQUUsR0FBRyxFQUFFLENBQUMsRUFBRSxLQUFLLEVBQUUsSUFBSSxFQUFFLElBQUksRUFBRSxJQUFJLEVBQUUsQ0FBQTtBQUNqRCxNQUFNLEdBQUcsR0FBRyxFQUFFLEdBQUcsRUFBRSxDQUFDLEVBQUUsS0FBSyxFQUFFLElBQUksRUFBRSxJQUFJLEVBQUUsSUFBSSxFQUFFLENBQUE7QUFFL0MsdUVBQXVFO0FBQ3ZFLG1EQUFtRDtBQUNuRCw2QkFDRSxPQUFlLEVBQ2YsT0FBaUIsRUFDakIsTUFBYyxFQUNkLE9BQWdCLEVBQ2hCLFFBQVEsR0FBbUIsRUFBRTtJQUU3QixNQUFNLE9BQU8sR0FBRyxHQUFHLEdBQUcsSUFBQSxzQkFBWSxFQUFDLE1BQU0sQ0FBQyxHQUFHLEdBQUcsQ0FBQTtJQUNoRCxNQUFNLEtBQUssR0FBRyxDQUFDLE9BQWUsRUFBRSxFQUFFLENBQ2hDLGFBQWEsR0FBRyxPQUFPLEdBQUcsSUFBSSxHQUFHLE9BQU8sR0FBRyxJQUFJLENBQUE7SUFDakQsTUFBTSxLQUFLLEdBQStELEVBQUUsQ0FBQTtJQUM1RSxTQUFTLEdBQUcsQ0FBQyxNQUFjLEVBQUUsS0FBbUIsRUFBRSxTQUFpQjtRQUNqRSxNQUFNLEdBQUcsR0FBRyxHQUFHLEdBQUcsSUFBQSxzQkFBWSxFQUFDLE1BQU0sQ0FBQyxHQUFHLEdBQUcsQ0FBQTtRQUM1QyxLQUFLLENBQUMsSUFBSSxDQUFDO1lBQ1QsTUFBTTtZQUNOLEtBQUs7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