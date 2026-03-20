import { NextResponse } from "next/server";
import { graphScopes, msalClient, redirectUri } from "@/lib/microsoft";

export async function GET() {
    try {
        const authCodeUrl = await msalClient.getAuthCodeUrl({
            scopes: graphScopes,
            redirectUri,
            prompt: "select_account",
        });

        return NextResponse.redirect(authCodeUrl);
    } catch (error) {
        console.error("Login route error:", error);
        return NextResponse.json(
            { error: "Failed to start Microsoft login" },
            { status: 500 }
        );
    }
}