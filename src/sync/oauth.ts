import { CodeChallengeMethod, OAuth2Client } from "google-auth-library"
import { randomBytes } from "node:crypto"

export const googleScopes = [
  "https://www.googleapis.com/auth/spreadsheets",
  "https://www.googleapis.com/auth/drive.metadata.readonly",
]
export type GoogleCredential =
  { client_email: string; private_key: string } | { refreshToken: string }

export function oauthEnabled() {
  return !!(
    process.env.SHEETS_OAUTH_CLIENT_ID &&
    process.env.SHEETS_OAUTH_CLIENT_SECRET &&
    process.env.SHEETS_OAUTH_REDIRECT_URI
  )
}
export function oauthClient() {
  if (!oauthEnabled()) throw new Error("Google sign-in is not configured.")
  return new OAuth2Client({
    clientId: process.env.SHEETS_OAUTH_CLIENT_ID,
    clientSecret: process.env.SHEETS_OAUTH_CLIENT_SECRET,
    redirectUri: process.env.SHEETS_OAUTH_REDIRECT_URI,
  })
}
export async function consent() {
  const client = oauthClient()
  const { codeVerifier, codeChallenge } =
    await client.generateCodeVerifierAsync()
  const state = "sheets." + randomBytes(32).toString("base64url")
  const url = client.generateAuthUrl({
    scope: googleScopes,
    access_type: "offline",
    prompt: "consent select_account",
    state,
    code_challenge: codeChallenge,
    code_challenge_method: CodeChallengeMethod.S256,
  })
  return { state, url, codeVerifier }
}
