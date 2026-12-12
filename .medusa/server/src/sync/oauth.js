"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.googleScopes = void 0;
exports.oauthEnabled = oauthEnabled;
exports.oauthClient = oauthClient;
exports.consent = consent;
const google_auth_library_1 = require("google-auth-library");
const node_crypto_1 = require("node:crypto");
exports.googleScopes = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.metadata.readonly",
];
function oauthEnabled() {
    return !!(process.env.SHEETS_OAUTH_CLIENT_ID &&
        process.env.SHEETS_OAUTH_CLIENT_SECRET &&
        process.env.SHEETS_OAUTH_REDIRECT_URI);
}
function oauthClient() {
    if (!oauthEnabled())
        throw new Error("Google sign-in is not configured.");
    return new google_auth_library_1.OAuth2Client({
        clientId: process.env.SHEETS_OAUTH_CLIENT_ID,
        clientSecret: process.env.SHEETS_OAUTH_CLIENT_SECRET,
        redirectUri: process.env.SHEETS_OAUTH_REDIRECT_URI,
    });
}
async function consent() {
    const client = oauthClient();
    const { codeVerifier, codeChallenge } = await client.generateCodeVerifierAsync();
    const state = "sheets." + (0, node_crypto_1.randomBytes)(32).toString("base64url");
    const url = client.generateAuthUrl({
        scope: exports.googleScopes,
        access_type: "offline",
        prompt: "consent select_account",
        state,
        code_challenge: codeChallenge,
        code_challenge_method: google_auth_library_1.CodeChallengeMethod.S256,
    });
    return { state, url, codeVerifier };
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoib2F1dGguanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9vYXV0aC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFVQSxvQ0FNQztBQUNELGtDQU9DO0FBQ0QsMEJBY0M7QUF2Q0QsNkRBQXVFO0FBQ3ZFLDZDQUF5QztBQUU1QixRQUFBLFlBQVksR0FBRztJQUMxQiw4Q0FBOEM7SUFDOUMseURBQXlEO0NBQzFELENBQUE7QUFJRCxTQUFnQixZQUFZO0lBQzFCLE9BQU8sQ0FBQyxDQUFDLENBQ1AsT0FBTyxDQUFDLEdBQUcsQ0FBQyxzQkFBc0I7UUFDbEMsT0FBTyxDQUFDLEdBQUcsQ0FBQywwQkFBMEI7UUFDdEMsT0FBTyxDQUFDLEdBQUcsQ0FBQyx5QkFBeUIsQ0FDdEMsQ0FBQTtBQUNILENBQUM7QUFDRCxTQUFnQixXQUFXO0lBQ3pCLElBQUksQ0FBQyxZQUFZLEVBQUU7UUFBRSxNQUFNLElBQUksS0FBSyxDQUFDLG1DQUFtQyxDQUFDLENBQUE7SUFDekUsT0FBTyxJQUFJLGtDQUFZLENBQUM7UUFDdEIsUUFBUSxFQUFFLE9BQU8sQ0FBQyxHQUFHLENBQUMsc0JBQXNCO1FBQzVDLFlBQVksRUFBRSxPQUFPLENBQUMsR0FBRyxDQUFDLDBCQUEwQjtRQUNwRCxXQUFXLEVBQUUsT0FBTyxDQUFDLEdBQUcsQ0FBQyx5QkFBeUI7S0FDbkQsQ0FBQyxDQUFBO0FBQ0osQ0FBQztBQUNNLEtBQUssVUFBVSxPQUFPO0lBQzNCLE1BQU0sTUFBTSxHQUFHLFdBQVcsRUFBRSxDQUFBO0lBQzVCLE1BQU0sRUFBRSxZQUFZLEVBQUUsYUFBYSxFQUFFLEdBQ25DLE1BQU0sTUFBTSxDQUFDLHlCQUF5QixFQUFFLENBQUE7SUFDMUMsTUFBTSxLQUFLLEdBQUcsU0FBUyxHQUFHLElBQUEseUJBQVcsRUFBQyxFQUFFLENBQUMsQ0FBQyxRQUFRLENBQUMsV0FBVyxDQUFDLENBQUE7SUFDL0QsTUFBTSxHQUFHLEdBQUcsTUFBTSxDQUFDLGVBQWUsQ0FBQztRQUNqQyxLQUFLLEVBQUUsb0JBQVk7UUFDbkIsV0FBVyxFQUFFLFNBQVM7UUFDdEIsTUFBTSxFQUFFLHdCQUF3QjtRQUNoQyxLQUFLO1FBQ0wsY0FBYyxFQUFFLGFBQWE7UUFDN0IscUJBQXFCLEVBQUUseUNBQW1CLENBQUMsSUFBSTtLQUNoRCxDQUFDLENBQUE7SUFDRixPQUFPLEVBQUUsS0FBSyxFQUFFLEdBQUcsRUFBRSxZQUFZLEVBQUUsQ0FBQTtBQUNyQyxDQUFDIn0=