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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoib2F1dGguanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL29hdXRoLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7OztBQUFBLDZEQUF1RTtBQUN2RSw2Q0FBeUM7QUFFNUIsUUFBQSxZQUFZLEdBQUc7SUFDMUIsOENBQThDO0lBQzlDLHlEQUF5RDtDQUMxRCxDQUFBO0FBSUQ7SUFDRSxPQUFPLENBQUMsQ0FBQyxDQUNQLE9BQU8sQ0FBQyxHQUFHLENBQUMsc0JBQXNCO1FBQ2xDLE9BQU8sQ0FBQyxHQUFHLENBQUMsMEJBQTBCO1FBQ3RDLE9BQU8sQ0FBQyxHQUFHLENBQUMseUJBQXlCLENBQ3RDLENBQUE7QUFDSCxDQUFDO0FBQ0Q7SUFDRSxJQUFJLENBQUMsWUFBWSxFQUFFO1FBQUUsTUFBTSxJQUFJLEtBQUssQ0FBQyxtQ0FBbUMsQ0FBQyxDQUFBO0lBQ3pFLE9BQU8sSUFBSSxrQ0FBWSxDQUFDO1FBQ3RCLFFBQVEsRUFBRSxPQUFPLENBQUMsR0FBRyxDQUFDLHNCQUFzQjtRQUM1QyxZQUFZLEVBQUUsT0FBTyxDQUFDLEdBQUcsQ0FBQywwQkFBMEI7UUFDcEQsV0FBVyxFQUFFLE9BQU8sQ0FBQyxHQUFHLENBQUMseUJBQXlCO0tBQ25ELENBQUMsQ0FBQTtBQUNKLENBQUM7QUFDTSxLQUFLO0lBQ1YsTUFBTSxNQUFNLEdBQUcsV0FBVyxFQUFFLENBQUE7SUFDNUIsTUFBTSxFQUFFLFlBQVksRUFBRSxhQUFhLEVBQUUsR0FDbkMsTUFBTSxNQUFNLENBQUMseUJBQXlCLEVBQUUsQ0FBQTtJQUMxQyxNQUFNLEtBQUssR0FBRyxTQUFTLEdBQUcsSUFBQSx5QkFBVyxFQUFDLEVBQUUsQ0FBQyxDQUFDLFFBQVEsQ0FBQyxXQUFXLENBQUMsQ0FBQTtJQUMvRCxNQUFNLEdBQUcsR0FBRyxNQUFNLENBQUMsZUFBZSxDQUFDO1FBQ2pDLEtBQUssRUFBRSxRQUFBLFlBQVk7UUFDbkIsV0FBVyxFQUFFLFNBQVM7UUFDdEIsTUFBTSxFQUFFLHdCQUF3QjtRQUNoQyxLQUFLO1FBQ0wsY0FBYyxFQUFFLGFBQWE7UUFDN0IscUJBQXFCLEVBQUUseUNBQW1CLENBQUMsSUFBSTtLQUNoRCxDQUFDLENBQUE7SUFDRixPQUFPLEVBQUUsS0FBSyxFQUFFLEdBQUcsRUFBRSxZQUFZLEVBQUUsQ0FBQTtBQUNyQyxDQUFDIn0=