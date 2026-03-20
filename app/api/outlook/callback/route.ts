import { NextRequest, NextResponse } from "next/server";
import { graphScopes, msalClient, redirectUri } from "@/lib/microsoft";

export async function GET(req: NextRequest) {
    try {
        const code = req.nextUrl.searchParams.get("code");

        if (!code) {
            return NextResponse.json({ error: "Missing code" }, { status: 400 });
        }

        const tokenResponse = await msalClient.acquireTokenByCode({
            code,
            scopes: graphScopes,
            redirectUri,
        });

        if (!tokenResponse?.accessToken) {
            return NextResponse.json(
                { error: "No access token received" },
                { status: 401 }
            );
        }

        const response = NextResponse.redirect(
            `${process.env.NEXT_PUBLIC_APP_URL}/?outlook=connected`
        );

        response.cookies.set("ms_access_token", tokenResponse.accessToken, {
            httpOnly: true,
            secure: process.env.NODE_ENV === "production",
            sameSite: "lax",
            path: "/",
            maxAge: 60 * 60,
        });

        return response;
    } catch (error) {
        console.error("Callback route error:", error);
        return NextResponse.json(
            { error: "Microsoft login failed" },
            { status: 500 }
        );
    }
}