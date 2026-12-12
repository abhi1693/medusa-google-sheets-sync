import type { Intent, Issue } from "./types";
export declare function retryTime(issue: Issue, creating: boolean): number | undefined;
export declare function interrupted(edit: Intent, reason?: string): Issue;
export declare function writeIssue(edit: Intent, error: unknown): Issue;
