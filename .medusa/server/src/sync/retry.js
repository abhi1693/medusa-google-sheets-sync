"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.retryTime = retryTime;
exports.interrupted = interrupted;
exports.writeIssue = writeIssue;
const catalog_1 = require("./catalog");
const transient = new Map([
    ["40001", "Concurrent database update"],
    ["40P01", "Database deadlock"],
    ["55P03", "Database lock unavailable"],
    ["ETIMEDOUT", "Store request timed out"],
    ["ECONNRESET", "Store connection reset"],
    ["ECONNREFUSED", "Store connection refused"],
    ["EAI_AGAIN", "Temporary network lookup failure"],
    ["57P03", "Database unavailable"],
]);
const legacyInterrupted = "Interrupted store write. Verify the native value before submitting a new edit.";
function retryTime(issue, creating) {
    if (issue.retryAt !== undefined)
        return issue.retryAt;
    if (!issue.attempts &&
        (issue.message === legacyInterrupted ||
            (creating &&
                issue.message === "Base price mapping is missing or changed.")))
        return 0;
}
function interrupted(edit, reason = "Interrupted store write") {
    const attempts = edit.attempts ?? 1;
    if (attempts >= 4)
        return {
            ...edit,
            attempts,
            message: reason +
                ". Retry limit reached. Verify the store value before editing again.",
        };
    const minutes = 2 ** (attempts - 1);
    return {
        ...edit,
        attempts,
        retryAt: Date.now() + minutes * 60000,
        message: reason +
            ". Will retry after " +
            minutes +
            (minutes === 1 ? " minute." : " minutes."),
    };
}
function writeIssue(edit, error) {
    if (error instanceof catalog_1.Conflict)
        return { ...edit, message: error.message };
    const code = error?.code;
    const reason = code && transient.get(code);
    if (reason)
        return interrupted(edit, reason);
    const safeCode = typeof code === "string" && /^[0-9A-Z]{5}$/.test(code) ? code : undefined;
    const frame = error instanceof Error
        ? error.stack?.match(/\n\s+at ([\w.]+) \(/)?.[1]
        : undefined;
    console.error("Google Sheets store write failed", {
        sku: edit.sku,
        field: edit.field,
        code: safeCode,
        frame,
    });
    return {
        ...edit,
        message: "Store write failed" +
            (safeCode ? " (" + safeCode + ")" : "") +
            ". Check the worker logs and verify the store value.",
    };
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmV0cnkuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9yZXRyeS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOztBQWVBLDhCQVNDO0FBQ0Qsa0NBd0JDO0FBQ0QsZ0NBd0JDO0FBekVELHVDQUFvQztBQUVwQyxNQUFNLFNBQVMsR0FBRyxJQUFJLEdBQUcsQ0FBQztJQUN4QixDQUFDLE9BQU8sRUFBRSw0QkFBNEIsQ0FBQztJQUN2QyxDQUFDLE9BQU8sRUFBRSxtQkFBbUIsQ0FBQztJQUM5QixDQUFDLE9BQU8sRUFBRSwyQkFBMkIsQ0FBQztJQUN0QyxDQUFDLFdBQVcsRUFBRSx5QkFBeUIsQ0FBQztJQUN4QyxDQUFDLFlBQVksRUFBRSx3QkFBd0IsQ0FBQztJQUN4QyxDQUFDLGNBQWMsRUFBRSwwQkFBMEIsQ0FBQztJQUM1QyxDQUFDLFdBQVcsRUFBRSxrQ0FBa0MsQ0FBQztJQUNqRCxDQUFDLE9BQU8sRUFBRSxzQkFBc0IsQ0FBQztDQUNsQyxDQUFDLENBQUE7QUFDRixNQUFNLGlCQUFpQixHQUNyQixnRkFBZ0YsQ0FBQTtBQUNsRixTQUFnQixTQUFTLENBQUMsS0FBWSxFQUFFLFFBQWlCO0lBQ3ZELElBQUksS0FBSyxDQUFDLE9BQU8sS0FBSyxTQUFTO1FBQUUsT0FBTyxLQUFLLENBQUMsT0FBTyxDQUFBO0lBQ3JELElBQ0UsQ0FBQyxLQUFLLENBQUMsUUFBUTtRQUNmLENBQUMsS0FBSyxDQUFDLE9BQU8sS0FBSyxpQkFBaUI7WUFDbEMsQ0FBQyxRQUFRO2dCQUNQLEtBQUssQ0FBQyxPQUFPLEtBQUssMkNBQTJDLENBQUMsQ0FBQztRQUVuRSxPQUFPLENBQUMsQ0FBQTtBQUNaLENBQUM7QUFDRCxTQUFnQixXQUFXLENBQ3pCLElBQVksRUFDWixNQUFNLEdBQUcseUJBQXlCO0lBRWxDLE1BQU0sUUFBUSxHQUFHLElBQUksQ0FBQyxRQUFRLElBQUksQ0FBQyxDQUFBO0lBQ25DLElBQUksUUFBUSxJQUFJLENBQUM7UUFDZixPQUFPO1lBQ0wsR0FBRyxJQUFJO1lBQ1AsUUFBUTtZQUNSLE9BQU8sRUFDTCxNQUFNO2dCQUNOLHFFQUFxRTtTQUN4RSxDQUFBO0lBQ0gsTUFBTSxPQUFPLEdBQUcsQ0FBQyxJQUFJLENBQUMsUUFBUSxHQUFHLENBQUMsQ0FBQyxDQUFBO0lBQ25DLE9BQU87UUFDTCxHQUFHLElBQUk7UUFDUCxRQUFRO1FBQ1IsT0FBTyxFQUFFLElBQUksQ0FBQyxHQUFHLEVBQUUsR0FBRyxPQUFPLEdBQUcsS0FBSztRQUNyQyxPQUFPLEVBQ0wsTUFBTTtZQUNOLHFCQUFxQjtZQUNyQixPQUFPO1lBQ1AsQ0FBQyxPQUFPLEtBQUssQ0FBQyxDQUFDLENBQUMsQ0FBQyxVQUFVLENBQUMsQ0FBQyxDQUFDLFdBQVcsQ0FBQztLQUM3QyxDQUFBO0FBQ0gsQ0FBQztBQUNELFNBQWdCLFVBQVUsQ0FBQyxJQUFZLEVBQUUsS0FBYztJQUNyRCxJQUFJLEtBQUssWUFBWSxrQkFBUTtRQUFFLE9BQU8sRUFBRSxHQUFHLElBQUksRUFBRSxPQUFPLEVBQUUsS0FBSyxDQUFDLE9BQU8sRUFBRSxDQUFBO0lBQ3pFLE1BQU0sSUFBSSxHQUFJLEtBQWtDLEVBQUUsSUFBSSxDQUFBO0lBQ3RELE1BQU0sTUFBTSxHQUFHLElBQUksSUFBSSxTQUFTLENBQUMsR0FBRyxDQUFDLElBQUksQ0FBQyxDQUFBO0lBQzFDLElBQUksTUFBTTtRQUFFLE9BQU8sV0FBVyxDQUFDLElBQUksRUFBRSxNQUFNLENBQUMsQ0FBQTtJQUM1QyxNQUFNLFFBQVEsR0FDWixPQUFPLElBQUksS0FBSyxRQUFRLElBQUksZUFBZSxDQUFDLElBQUksQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLENBQUMsSUFBSSxDQUFDLENBQUMsQ0FBQyxTQUFTLENBQUE7SUFDM0UsTUFBTSxLQUFLLEdBQ1QsS0FBSyxZQUFZLEtBQUs7UUFDcEIsQ0FBQyxDQUFDLEtBQUssQ0FBQyxLQUFLLEVBQUUsS0FBSyxDQUFDLHFCQUFxQixDQUFDLEVBQUUsQ0FBQyxDQUFDLENBQUM7UUFDaEQsQ0FBQyxDQUFDLFNBQVMsQ0FBQTtJQUNmLE9BQU8sQ0FBQyxLQUFLLENBQUMsa0NBQWtDLEVBQUU7UUFDaEQsR0FBRyxFQUFFLElBQUksQ0FBQyxHQUFHO1FBQ2IsS0FBSyxFQUFFLElBQUksQ0FBQyxLQUFLO1FBQ2pCLElBQUksRUFBRSxRQUFRO1FBQ2QsS0FBSztLQUNOLENBQUMsQ0FBQTtJQUNGLE9BQU87UUFDTCxHQUFHLElBQUk7UUFDUCxPQUFPLEVBQ0wsb0JBQW9CO1lBQ3BCLENBQUMsUUFBUSxDQUFDLENBQUMsQ0FBQyxJQUFJLEdBQUcsUUFBUSxHQUFHLEdBQUcsQ0FBQyxDQUFDLENBQUMsRUFBRSxDQUFDO1lBQ3ZDLHFEQUFxRDtLQUN4RCxDQUFBO0FBQ0gsQ0FBQyJ9