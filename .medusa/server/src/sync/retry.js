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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmV0cnkuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3JldHJ5LnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7O0FBQ0EsdUNBQW9DO0FBRXBDLE1BQU0sU0FBUyxHQUFHLElBQUksR0FBRyxDQUFDO0lBQ3hCLENBQUMsT0FBTyxFQUFFLDRCQUE0QixDQUFDO0lBQ3ZDLENBQUMsT0FBTyxFQUFFLG1CQUFtQixDQUFDO0lBQzlCLENBQUMsT0FBTyxFQUFFLDJCQUEyQixDQUFDO0lBQ3RDLENBQUMsV0FBVyxFQUFFLHlCQUF5QixDQUFDO0lBQ3hDLENBQUMsWUFBWSxFQUFFLHdCQUF3QixDQUFDO0lBQ3hDLENBQUMsY0FBYyxFQUFFLDBCQUEwQixDQUFDO0lBQzVDLENBQUMsV0FBVyxFQUFFLGtDQUFrQyxDQUFDO0lBQ2pELENBQUMsT0FBTyxFQUFFLHNCQUFzQixDQUFDO0NBQ2xDLENBQUMsQ0FBQTtBQUNGLHNFQUFzRTtBQUN0RSxzRUFBc0U7QUFDdEUsdUJBQThCLEtBQVk7SUFDeEMsT0FBTyxDQUNMLEtBQUssQ0FBQyxjQUFjLEtBQUssSUFBSTtRQUM3QixLQUFLLENBQUMsT0FBTyxLQUFLLFNBQVM7UUFDM0IsNkdBQTZHLENBQUMsSUFBSSxDQUNoSCxLQUFLLENBQUMsT0FBTyxDQUNkO1FBQ0QsS0FBSyxDQUFDLE9BQU8sQ0FBQyxRQUFRLENBQ3BCLHFFQUFxRSxDQUN0RSxDQUNGLENBQUE7QUFDSCxDQUFDO0FBRUQscUJBQ0UsSUFBWSxFQUNaLE1BQU0sR0FBRyx5QkFBeUI7SUFFbEMsTUFBTSxRQUFRLEdBQUcsSUFBSSxDQUFDLFFBQVEsSUFBSSxDQUFDLENBQUE7SUFDbkMsSUFBSSxRQUFRLElBQUksQ0FBQztRQUNmLE9BQU87WUFDTCxHQUFHLElBQUk7WUFDUCxjQUFjLEVBQUUsSUFBSTtZQUNwQixRQUFRO1lBQ1IsT0FBTyxFQUNMLE1BQU07Z0JBQ04scUVBQXFFO1NBQ3hFLENBQUE7SUFDSCxNQUFNLE9BQU8sR0FBRyxDQUFDLElBQUksQ0FBQyxRQUFRLEdBQUcsQ0FBQyxDQUFDLENBQUE7SUFDbkMsT0FBTztRQUNMLEdBQUcsSUFBSTtRQUNQLGNBQWMsRUFBRSxJQUFJO1FBQ3BCLFFBQVE7UUFDUixPQUFPLEVBQUUsSUFBSSxDQUFDLEdBQUcsRUFBRSxHQUFHLE9BQU8sR0FBRyxLQUFLO1FBQ3JDLE9BQU8sRUFDTCxNQUFNO1lBQ04scUJBQXFCO1lBQ3JCLE9BQU87WUFDUCxDQUFDLE9BQU8sS0FBSyxDQUFDLENBQUMsQ0FBQyxDQUFDLFVBQVUsQ0FBQyxDQUFDLENBQUMsV0FBVyxDQUFDO0tBQzdDLENBQUE7QUFDSCxDQUFDO0FBQ0Qsb0JBQTJCLElBQVksRUFBRSxLQUFjO0lBQ3JELElBQUksS0FBSyxZQUFZLGtCQUFRO1FBQUUsT0FBTyxFQUFFLEdBQUcsSUFBSSxFQUFFLE9BQU8sRUFBRSxLQUFLLENBQUMsT0FBTyxFQUFFLENBQUE7SUFDekUsTUFBTSxJQUFJLEdBQUksS0FBa0MsRUFBRSxJQUFJLENBQUE7SUFDdEQsTUFBTSxNQUFNLEdBQUcsSUFBSSxJQUFJLFNBQVMsQ0FBQyxHQUFHLENBQUMsSUFBSSxDQUFDLENBQUE7SUFDMUMsSUFBSSxNQUFNO1FBQUUsT0FBTyxXQUFXLENBQUMsSUFBSSxFQUFFLE1BQU0sQ0FBQyxDQUFBO0lBQzVDLE1BQU0sUUFBUSxHQUNaLE9BQU8sSUFBSSxLQUFLLFFBQVEsSUFBSSxlQUFlLENBQUMsSUFBSSxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLFNBQVMsQ0FBQTtJQUMzRSxNQUFNLEtBQUssR0FDVCxLQUFLLFlBQVksS0FBSztRQUNwQixDQUFDLENBQUMsS0FBSyxDQUFDLEtBQUssRUFBRSxLQUFLLENBQUMscUJBQXFCLENBQUMsRUFBRSxDQUFDLENBQUMsQ0FBQztRQUNoRCxDQUFDLENBQUMsU0FBUyxDQUFBO0lBQ2YsT0FBTyxDQUFDLEtBQUssQ0FBQyxrQ0FBa0MsRUFBRTtRQUNoRCxHQUFHLEVBQUUsSUFBSSxDQUFDLEdBQUc7UUFDYixLQUFLLEVBQUUsSUFBSSxDQUFDLEtBQUs7UUFDakIsSUFBSSxFQUFFLFFBQVE7UUFDZCxLQUFLO0tBQ04sQ0FBQyxDQUFBO0lBQ0YsT0FBTztRQUNMLEdBQUcsSUFBSTtRQUNQLGNBQWMsRUFBRSxJQUFJO1FBQ3BCLE9BQU8sRUFDTCxvQ0FBb0M7WUFDcEMsQ0FBQyxRQUFRLENBQUMsQ0FBQyxDQUFDLElBQUksR0FBRyxRQUFRLEdBQUcsR0FBRyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUM7WUFDdkMscURBQXFEO0tBQ3hELENBQUE7QUFDSCxDQUFDIn0=