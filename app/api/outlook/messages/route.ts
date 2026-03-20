import { cookies } from "next/headers";
import { NextResponse } from "next/server";

export async function GET() {
    try {
        const cookieStore = await cookies();
        const accessToken = cookieStore.get("ms_access_token")?.value;

        if (!accessToken) {
            return NextResponse.json({ error: "Not connected" }, { status: 401 });
        }

        const url =
            "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages" +
            "?$select=id,subject,from,receivedDateTime,bodyPreview,hasAttachments,isRead" +
            "&$top=20" +
            "&$orderby=receivedDateTime desc";

        const response = await fetch(url, {
            headers: {
                Authorization: `Bearer ${accessToken}`,
            },
            cache: "no-store",
        });

        const data = await response.json();

        if (!response.ok) {
            return NextResponse.json(
                { error: "Failed to fetch messages", details: data },
                { status: response.status }
            );
        }

        return NextResponse.json(data);
    } catch (error: any) {
        console.error("Messages route error:", error);
        return NextResponse.json(
            { error: "Server error", details: error?.message || "Unknown error" },
            { status: 500 }
        );
    }
}