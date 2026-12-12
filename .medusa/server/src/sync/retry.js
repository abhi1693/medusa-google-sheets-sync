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
    // 0.0.4 saved this generic message when the scheduled job could not
    // open a transaction. Recheck the same edit once against its baseline.
    if (issue.message ===
        "Store write failed. Check the worker logs and verify the store value." &&
        (issue.attempts ?? 1) < 4)
        return 0;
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
        message: "Store update could not be verified" +
            (safeCode ? " (" + safeCode + ")" : "") +
            ". Check the worker logs and verify the store value.",
    };
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmV0cnkuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9yZXRyeS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOztBQWVBLDhCQWlCQztBQUNELGtDQXdCQztBQUNELGdDQXdCQztBQWpGRCx1Q0FBb0M7QUFFcEMsTUFBTSxTQUFTLEdBQUcsSUFBSSxHQUFHLENBQUM7SUFDeEIsQ0FBQyxPQUFPLEVBQUUsNEJBQTRCLENBQUM7SUFDdkMsQ0FBQyxPQUFPLEVBQUUsbUJBQW1CLENBQUM7SUFDOUIsQ0FBQyxPQUFPLEVBQUUsMkJBQTJCLENBQUM7SUFDdEMsQ0FBQyxXQUFXLEVBQUUseUJBQXlCLENBQUM7SUFDeEMsQ0FBQyxZQUFZLEVBQUUsd0JBQXdCLENBQUM7SUFDeEMsQ0FBQyxjQUFjLEVBQUUsMEJBQTBCLENBQUM7SUFDNUMsQ0FBQyxXQUFXLEVBQUUsa0NBQWtDLENBQUM7SUFDakQsQ0FBQyxPQUFPLEVBQUUsc0JBQXNCLENBQUM7Q0FDbEMsQ0FBQyxDQUFBO0FBQ0YsTUFBTSxpQkFBaUIsR0FDckIsZ0ZBQWdGLENBQUE7QUFDbEYsU0FBZ0IsU0FBUyxDQUFDLEtBQVksRUFBRSxRQUFpQjtJQUN2RCxJQUFJLEtBQUssQ0FBQyxPQUFPLEtBQUssU0FBUztRQUFFLE9BQU8sS0FBSyxDQUFDLE9BQU8sQ0FBQTtJQUNyRCxvRUFBb0U7SUFDcEUsdUVBQXVFO0lBQ3ZFLElBQ0UsS0FBSyxDQUFDLE9BQU87UUFDWCx1RUFBdUU7UUFDekUsQ0FBQyxLQUFLLENBQUMsUUFBUSxJQUFJLENBQUMsQ0FBQyxHQUFHLENBQUM7UUFFekIsT0FBTyxDQUFDLENBQUE7SUFDVixJQUNFLENBQUMsS0FBSyxDQUFDLFFBQVE7UUFDZixDQUFDLEtBQUssQ0FBQyxPQUFPLEtBQUssaUJBQWlCO1lBQ2xDLENBQUMsUUFBUTtnQkFDUCxLQUFLLENBQUMsT0FBTyxLQUFLLDJDQUEyQyxDQUFDLENBQUM7UUFFbkUsT0FBTyxDQUFDLENBQUE7QUFDWixDQUFDO0FBQ0QsU0FBZ0IsV0FBVyxDQUN6QixJQUFZLEVBQ1osTUFBTSxHQUFHLHlCQUF5QjtJQUVsQyxNQUFNLFFBQVEsR0FBRyxJQUFJLENBQUMsUUFBUSxJQUFJLENBQUMsQ0FBQTtJQUNuQyxJQUFJLFFBQVEsSUFBSSxDQUFDO1FBQ2YsT0FBTztZQUNMLEdBQUcsSUFBSTtZQUNQLFFBQVE7WUFDUixPQUFPLEVBQ0wsTUFBTTtnQkFDTixxRUFBcUU7U0FDeEUsQ0FBQTtJQUNILE1BQU0sT0FBTyxHQUFHLENBQUMsSUFBSSxDQUFDLFFBQVEsR0FBRyxDQUFDLENBQUMsQ0FBQTtJQUNuQyxPQUFPO1FBQ0wsR0FBRyxJQUFJO1FBQ1AsUUFBUTtRQUNSLE9BQU8sRUFBRSxJQUFJLENBQUMsR0FBRyxFQUFFLEdBQUcsT0FBTyxHQUFHLEtBQUs7UUFDckMsT0FBTyxFQUNMLE1BQU07WUFDTixxQkFBcUI7WUFDckIsT0FBTztZQUNQLENBQUMsT0FBTyxLQUFLLENBQUMsQ0FBQyxDQUFDLENBQUMsVUFBVSxDQUFDLENBQUMsQ0FBQyxXQUFXLENBQUM7S0FDN0MsQ0FBQTtBQUNILENBQUM7QUFDRCxTQUFnQixVQUFVLENBQUMsSUFBWSxFQUFFLEtBQWM7SUFDckQsSUFBSSxLQUFLLFlBQVksa0JBQVE7UUFBRSxPQUFPLEVBQUUsR0FBRyxJQUFJLEVBQUUsT0FBTyxFQUFFLEtBQUssQ0FBQyxPQUFPLEVBQUUsQ0FBQTtJQUN6RSxNQUFNLElBQUksR0FBSSxLQUFrQyxFQUFFLElBQUksQ0FBQTtJQUN0RCxNQUFNLE1BQU0sR0FBRyxJQUFJLElBQUksU0FBUyxDQUFDLEdBQUcsQ0FBQyxJQUFJLENBQUMsQ0FBQTtJQUMxQyxJQUFJLE1BQU07UUFBRSxPQUFPLFdBQVcsQ0FBQyxJQUFJLEVBQUUsTUFBTSxDQUFDLENBQUE7SUFDNUMsTUFBTSxRQUFRLEdBQ1osT0FBTyxJQUFJLEtBQUssUUFBUSxJQUFJLGVBQWUsQ0FBQyxJQUFJLENBQUMsSUFBSSxDQUFDLENBQUMsQ0FBQyxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsU0FBUyxDQUFBO0lBQzNFLE1BQU0sS0FBSyxHQUNULEtBQUssWUFBWSxLQUFLO1FBQ3BCLENBQUMsQ0FBQyxLQUFLLENBQUMsS0FBSyxFQUFFLEtBQUssQ0FBQyxxQkFBcUIsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFDO1FBQ2hELENBQUMsQ0FBQyxTQUFTLENBQUE7SUFDZixPQUFPLENBQUMsS0FBSyxDQUFDLGtDQUFrQyxFQUFFO1FBQ2hELEdBQUcsRUFBRSxJQUFJLENBQUMsR0FBRztRQUNiLEtBQUssRUFBRSxJQUFJLENBQUMsS0FBSztRQUNqQixJQUFJLEVBQUUsUUFBUTtRQUNkLEtBQUs7S0FDTixDQUFDLENBQUE7SUFDRixPQUFPO1FBQ0wsR0FBRyxJQUFJO1FBQ1AsT0FBTyxFQUNMLG9DQUFvQztZQUNwQyxDQUFDLFFBQVEsQ0FBQyxDQUFDLENBQUMsSUFBSSxHQUFHLFFBQVEsR0FBRyxHQUFHLENBQUMsQ0FBQyxDQUFDLEVBQUUsQ0FBQztZQUN2QyxxREFBcUQ7S0FDeEQsQ0FBQTtBQUNILENBQUMifQ==