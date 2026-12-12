import type { Intent, Issue } from "./types";
export declare function canRetryWrite(issue: Issue): boolean;
export declare function interrupted(edit: Intent, reason?: string): Issue;
export declare function writeIssue(edit: Intent, error: unknown): Issue;
