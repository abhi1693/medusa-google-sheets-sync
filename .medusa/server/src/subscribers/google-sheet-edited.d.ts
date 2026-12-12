import type { SubscriberArgs, SubscriberConfig } from "@medusajs/framework";
export default function edited({ container, event, }: SubscriberArgs<{
    id: string;
}>): Promise<void>;
export declare const config: SubscriberConfig;
