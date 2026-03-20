import { ConfidentialClientApplication } from "@azure/msal-node";

const clientId = process.env.MICROSOFT_CLIENT_ID!;
const clientSecret = process.env.MICROSOFT_CLIENT_SECRET!;
const redirectUri = process.env.MICROSOFT_REDIRECT_URI!;

export const msalClient = new ConfidentialClientApplication({
    auth: {
        clientId,
        clientSecret,
        authority: "https://login.microsoftonline.com/consumers",
    },
});

export const graphScopes = [
    "openid",
    "profile",
    "email",
    "offline_access",
    "https://graph.microsoft.com/Mail.Read",
];

export { redirectUri };