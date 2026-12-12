import { OAuth2Client } from "google-auth-library";
export declare const googleScopes: string[];
export type GoogleCredential = {
    client_email: string;
    private_key: string;
} | {
    refreshToken: string;
};
export declare function oauthEnabled(): boolean;
export declare function oauthClient(): OAuth2Client;
export declare function consent(): Promise<{
    state: string;
    url: string;
    codeVerifier: string;
}>;
