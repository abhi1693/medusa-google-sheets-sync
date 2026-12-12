"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.canRetryWrite = canRetryWrite;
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
// Older checkpoints predate the structured flag. Only recognize known
// write failures, never validation, mapping or reservation conflicts.
function canRetryWrite(issue) {
    return (issue.retryableWrite === true ||
        issue.retryAt !== undefined ||
        /^(Store update could not be verified(?: \([A-Z0-9]{5}\))?\.|Store write failed\.|Interrupted store write\.)/.test(issue.message) ||
        issue.message.endsWith(". Retry limit reached. Verify the store value before editing again."));
}
function interrupted(edit, reason = "Interrupted store write") {
    const attempts = edit.attempts ?? 1;
    if (attempts >= 4)
        return {
            ...edit,
            retryableWrite: true,
            attempts,
            message: reason +
                ". Retry limit reached. Verify the store value before editing again.",
        };
    const minutes = 2 ** (attempts - 1);
    return {
        ...edit,
        retryableWrite: true,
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
        retryableWrite: true,
        message: "Store update could not be verified" +
            (safeCode ? " (" + safeCode + ")" : "") +
            ". Check the worker logs and verify the store value.",
    };
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmV0cnkuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9yZXRyeS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOztBQWVBLHNDQVdDO0FBRUQsa0NBMEJDO0FBQ0QsZ0NBeUJDO0FBL0VELHVDQUFvQztBQUVwQyxNQUFNLFNBQVMsR0FBRyxJQUFJLEdBQUcsQ0FBQztJQUN4QixDQUFDLE9BQU8sRUFBRSw0QkFBNEIsQ0FBQztJQUN2QyxDQUFDLE9BQU8sRUFBRSxtQkFBbUIsQ0FBQztJQUM5QixDQUFDLE9BQU8sRUFBRSwyQkFBMkIsQ0FBQztJQUN0QyxDQUFDLFdBQVcsRUFBRSx5QkFBeUIsQ0FBQztJQUN4QyxDQUFDLFlBQVksRUFBRSx3QkFBd0IsQ0FBQztJQUN4QyxDQUFDLGNBQWMsRUFBRSwwQkFBMEIsQ0FBQztJQUM1QyxDQUFDLFdBQVcsRUFBRSxrQ0FBa0MsQ0FBQztJQUNqRCxDQUFDLE9BQU8sRUFBRSxzQkFBc0IsQ0FBQztDQUNsQyxDQUFDLENBQUE7QUFDRixzRUFBc0U7QUFDdEUsc0VBQXNFO0FBQ3RFLFNBQWdCLGFBQWEsQ0FBQyxLQUFZO0lBQ3hDLE9BQU8sQ0FDTCxLQUFLLENBQUMsY0FBYyxLQUFLLElBQUk7UUFDN0IsS0FBSyxDQUFDLE9BQU8sS0FBSyxTQUFTO1FBQzNCLDZHQUE2RyxDQUFDLElBQUksQ0FDaEgsS0FBSyxDQUFDLE9BQU8sQ0FDZDtRQUNELEtBQUssQ0FBQyxPQUFPLENBQUMsUUFBUSxDQUNwQixxRUFBcUUsQ0FDdEUsQ0FDRixDQUFBO0FBQ0gsQ0FBQztBQUVELFNBQWdCLFdBQVcsQ0FDekIsSUFBWSxFQUNaLE1BQU0sR0FBRyx5QkFBeUI7SUFFbEMsTUFBTSxRQUFRLEdBQUcsSUFBSSxDQUFDLFFBQVEsSUFBSSxDQUFDLENBQUE7SUFDbkMsSUFBSSxRQUFRLElBQUksQ0FBQztRQUNmLE9BQU87WUFDTCxHQUFHLElBQUk7WUFDUCxjQUFjLEVBQUUsSUFBSTtZQUNwQixRQUFRO1lBQ1IsT0FBTyxFQUNMLE1BQU07Z0JBQ04scUVBQXFFO1NBQ3hFLENBQUE7SUFDSCxNQUFNLE9BQU8sR0FBRyxDQUFDLElBQUksQ0FBQyxRQUFRLEdBQUcsQ0FBQyxDQUFDLENBQUE7SUFDbkMsT0FBTztRQUNMLEdBQUcsSUFBSTtRQUNQLGNBQWMsRUFBRSxJQUFJO1FBQ3BCLFFBQVE7UUFDUixPQUFPLEVBQUUsSUFBSSxDQUFDLEdBQUcsRUFBRSxHQUFHLE9BQU8sR0FBRyxLQUFLO1FBQ3JDLE9BQU8sRUFDTCxNQUFNO1lBQ04scUJBQXFCO1lBQ3JCLE9BQU87WUFDUCxDQUFDLE9BQU8sS0FBSyxDQUFDLENBQUMsQ0FBQyxDQUFDLFVBQVUsQ0FBQyxDQUFDLENBQUMsV0FBVyxDQUFDO0tBQzdDLENBQUE7QUFDSCxDQUFDO0FBQ0QsU0FBZ0IsVUFBVSxDQUFDLElBQVksRUFBRSxLQUFjO0lBQ3JELElBQUksS0FBSyxZQUFZLGtCQUFRO1FBQUUsT0FBTyxFQUFFLEdBQUcsSUFBSSxFQUFFLE9BQU8sRUFBRSxLQUFLLENBQUMsT0FBTyxFQUFFLENBQUE7SUFDekUsTUFBTSxJQUFJLEdBQUksS0FBa0MsRUFBRSxJQUFJLENBQUE7SUFDdEQsTUFBTSxNQUFNLEdBQUcsSUFBSSxJQUFJLFNBQVMsQ0FBQyxHQUFHLENBQUMsSUFBSSxDQUFDLENBQUE7SUFDMUMsSUFBSSxNQUFNO1FBQUUsT0FBTyxXQUFXLENBQUMsSUFBSSxFQUFFLE1BQU0sQ0FBQyxDQUFBO0lBQzVDLE1BQU0sUUFBUSxHQUNaLE9BQU8sSUFBSSxLQUFLLFFBQVEsSUFBSSxlQUFlLENBQUMsSUFBSSxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLFNBQVMsQ0FBQTtJQUMzRSxNQUFNLEtBQUssR0FDVCxLQUFLLFlBQVksS0FBSztRQUNwQixDQUFDLENBQUMsS0FBSyxDQUFDLEtBQUssRUFBRSxLQUFLLENBQUMscUJBQXFCLENBQUMsRUFBRSxDQUFDLENBQUMsQ0FBQztRQUNoRCxDQUFDLENBQUMsU0FBUyxDQUFBO0lBQ2YsT0FBTyxDQUFDLEtBQUssQ0FBQyxrQ0FBa0MsRUFBRTtRQUNoRCxHQUFHLEVBQUUsSUFBSSxDQUFDLEdBQUc7UUFDYixLQUFLLEVBQUUsSUFBSSxDQUFDLEtBQUs7UUFDakIsSUFBSSxFQUFFLFFBQVE7UUFDZCxLQUFLO0tBQ04sQ0FBQyxDQUFBO0lBQ0YsT0FBTztRQUNMLEdBQUcsSUFBSTtRQUNQLGNBQWMsRUFBRSxJQUFJO1FBQ3BCLE9BQU8sRUFDTCxvQ0FBb0M7WUFDcEMsQ0FBQyxRQUFRLENBQUMsQ0FBQyxDQUFDLElBQUksR0FBRyxRQUFRLEdBQUcsR0FBRyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUM7WUFDdkMscURBQXFEO0tBQ3hELENBQUE7QUFDSCxDQUFDIn0=