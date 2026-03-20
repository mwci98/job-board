import { cookies } from "next/headers";
import { NextRequest, NextResponse } from "next/server";

export async function GET(
    _req: NextRequest,
    { params }: { params: Promise<{ id: string }> }
) {
    try {
        const cookieStore = await cookies();
        const accessToken = cookieStore.get("ms_access_token")?.value;
        const { id } = await params;

        if (!accessToken) {
            return NextResponse.json({ error: "Not connected" }, { status: 401 });
        }

        const messageRes = await fetch(
            `https://graph.microsoft.com/v1.0/me/messages/${id}?$select=id,subject,from,receivedDateTime,body,bodyPreview,hasAttachments`,
            {
                headers: {
                    Authorization: `Bearer ${accessToken}`,
                },
                cache: "no-store",
            }
        );

        const message = await messageRes.json();

        if (!messageRes.ok) {
            return NextResponse.json(
                { error: "Failed to fetch message", details: message },
                { status: messageRes.status }
            );
        }

        let attachments: any[] = [];

        if (message?.hasAttachments) {
            const attachmentRes = await fetch(
                `https://graph.microsoft.com/v1.0/me/messages/${id}/attachments`,
                {
                    headers: {
                        Authorization: `Bearer ${accessToken}`,
                    },
                    cache: "no-store",
                }
            );

            const attachmentData = await attachmentRes.json();

            if (attachmentRes.ok) {
                attachments = attachmentData.value || [];
            }
        }

        return NextResponse.json({ message, attachments });
    } catch (error: any) {
        console.error("Message detail route error:", error);
        return NextResponse.json(
            { error: "Server error", details: error?.message || "Unknown error" },
            { status: 500 }
        );
    }
}