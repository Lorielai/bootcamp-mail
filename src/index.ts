#!/usr/bin/env node
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { getAccessToken } from "./auth.js";
import { graph } from "./graph.js";

const server = new McpServer({ name: "outlook-mcp", version: "0.1.0" });

function ok(text: string) {
  return { content: [{ type: "text" as const, text }] };
}
function fail(e: unknown) {
  const msg = e instanceof Error ? e.message : String(e);
  return { content: [{ type: "text" as const, text: `エラー: ${msg}` }], isError: true };
}

const recipients = (addrs: string[]) =>
  addrs.map((a) => ({ emailAddress: { address: a } }));

// ── whoami ───────────────────────────────────────────────────────────────
server.tool(
  "whoami",
  "サインイン中のユーザー情報（氏名・メールアドレス）を取得します。認証確認に使えます。",
  {},
  async () => {
    try {
      const token = await getAccessToken();
      const me = await graph("GET", "/me", token);
      return ok(
        JSON.stringify(
          { name: me.displayName, email: me.mail ?? me.userPrincipalName },
          null,
          2
        )
      );
    } catch (e) {
      return fail(e);
    }
  }
);

// ── list_messages ──────────────────────────────────────────────────────────
server.tool(
  "list_messages",
  "受信トレイのメールを一覧/検索します。query を指定すると全文検索、省略すると新着順で返します。",
  {
    query: z.string().optional().describe("検索キーワード（省略時は新着順）"),
    top: z.number().int().min(1).max(50).optional().describe("取得件数（既定10）"),
  },
  async ({ query, top }) => {
    try {
      const token = await getAccessToken();
      const n = top ?? 10;
      const select = "$select=id,subject,from,receivedDateTime,bodyPreview,isRead";
      const apiPath = query
        ? `/me/messages?$search="${encodeURIComponent(query)}"&${select}&$top=${n}`
        : `/me/messages?${select}&$top=${n}&$orderby=receivedDateTime desc`;
      const data = await graph("GET", apiPath, token);
      const items = (data.value ?? []).map((m: any) => ({
        id: m.id,
        from: m.from?.emailAddress?.address,
        subject: m.subject,
        received: m.receivedDateTime,
        isRead: m.isRead,
        preview: m.bodyPreview,
      }));
      return ok(JSON.stringify(items, null, 2));
    } catch (e) {
      return fail(e);
    }
  }
);

// ── get_message ──────────────────────────────────────────────────────────
server.tool(
  "get_message",
  "メッセージ ID を指定して、メール本文を含む詳細を取得します。",
  {
    id: z.string().describe("list_messages が返す id"),
  },
  async ({ id }) => {
    try {
      const token = await getAccessToken();
      const m = await graph(
        "GET",
        `/me/messages/${encodeURIComponent(id)}?$select=subject,from,toRecipients,ccRecipients,receivedDateTime,body`,
        token
      );
      const out = {
        subject: m.subject,
        from: m.from?.emailAddress?.address,
        to: (m.toRecipients ?? []).map((r: any) => r.emailAddress?.address),
        cc: (m.ccRecipients ?? []).map((r: any) => r.emailAddress?.address),
        received: m.receivedDateTime,
        bodyType: m.body?.contentType,
        body: m.body?.content,
      };
      return ok(JSON.stringify(out, null, 2));
    } catch (e) {
      return fail(e);
    }
  }
);

// ── send_mail ──────────────────────────────────────────────────────────
server.tool(
  "send_mail",
  "メールを送信します。",
  {
    to: z.array(z.string()).min(1).describe("宛先メールアドレスの配列"),
    subject: z.string(),
    body: z.string(),
    cc: z.array(z.string()).optional(),
    bodyType: z.enum(["Text", "HTML"]).optional().describe("既定 Text"),
  },
  async ({ to, subject, body, cc, bodyType }) => {
    try {
      const token = await getAccessToken();
      const message = {
        subject,
        body: { contentType: bodyType ?? "Text", content: body },
        toRecipients: recipients(to),
        ccRecipients: recipients(cc ?? []),
      };
      await graph("POST", "/me/sendMail", token, { message, saveToSentItems: true });
      return ok(`送信しました: 宛先 ${to.join(", ")} / 件名「${subject}」`);
    } catch (e) {
      return fail(e);
    }
  }
);

// ── create_draft ──────────────────────────────────────────────────────────
server.tool(
  "create_draft",
  "メールの下書きを作成します（送信はしません）。",
  {
    to: z.array(z.string()).min(1),
    subject: z.string(),
    body: z.string(),
    cc: z.array(z.string()).optional(),
    bodyType: z.enum(["Text", "HTML"]).optional(),
  },
  async ({ to, subject, body, cc, bodyType }) => {
    try {
      const token = await getAccessToken();
      const draft = await graph("POST", "/me/messages", token, {
        subject,
        body: { contentType: bodyType ?? "Text", content: body },
        toRecipients: recipients(to),
        ccRecipients: recipients(cc ?? []),
      });
      return ok(`下書きを作成しました（id: ${draft.id}）`);
    } catch (e) {
      return fail(e);
    }
  }
);

// ── list_events ──────────────────────────────────────────────────────────
server.tool(
  "list_events",
  "カレンダーの予定を取得します（既定は現在から7日間）。",
  {
    start: z.string().optional().describe("ISO 日時の開始（省略時は現在）"),
    end: z.string().optional().describe("ISO 日時の終了（省略時は7日後）"),
    top: z.number().int().min(1).max(50).optional().describe("取得件数（既定25）"),
  },
  async ({ start, end, top }) => {
    try {
      const token = await getAccessToken();
      const s = start ? new Date(start) : new Date();
      const e = end ? new Date(end) : new Date(Date.now() + 7 * 24 * 3600 * 1000);
      const n = top ?? 25;
      const apiPath =
        `/me/calendarView?startDateTime=${s.toISOString()}&endDateTime=${e.toISOString()}` +
        `&$select=subject,start,end,location,organizer&$orderby=start/dateTime&$top=${n}`;
      const data = await graph("GET", apiPath, token);
      const items = (data.value ?? []).map((ev: any) => ({
        subject: ev.subject,
        start: `${ev.start?.dateTime} (${ev.start?.timeZone})`,
        end: `${ev.end?.dateTime} (${ev.end?.timeZone})`,
        location: ev.location?.displayName,
        organizer: ev.organizer?.emailAddress?.address,
      }));
      return ok(JSON.stringify(items, null, 2));
    } catch (e) {
      return fail(e);
    }
  }
);

// ── create_event ──────────────────────────────────────────────────────────
server.tool(
  "create_event",
  "カレンダーに予定を作成します。日時は 2026-06-20T10:00:00 形式（オフセットなし）で、timeZone と合わせて指定します。",
  {
    subject: z.string(),
    start: z.string().describe("開始日時 例: 2026-06-20T10:00:00"),
    end: z.string().describe("終了日時 例: 2026-06-20T11:00:00"),
    timeZone: z.string().optional().describe("既定 Tokyo Standard Time"),
    attendees: z.array(z.string()).optional().describe("出席者メールアドレス"),
    location: z.string().optional(),
    body: z.string().optional().describe("本文/メモ"),
  },
  async ({ subject, start, end, timeZone, attendees, location, body }) => {
    try {
      const token = await getAccessToken();
      const tz = timeZone ?? "Tokyo Standard Time";
      const event: any = {
        subject,
        start: { dateTime: start, timeZone: tz },
        end: { dateTime: end, timeZone: tz },
      };
      if (location) event.location = { displayName: location };
      if (body) event.body = { contentType: "Text", content: body };
      if (attendees?.length) {
        event.attendees = attendees.map((a) => ({
          emailAddress: { address: a },
          type: "required",
        }));
      }
      const created = await graph("POST", "/me/events", token, event);
      return ok(`予定を作成しました:「${subject}」${start}〜${end} (${tz}) / id: ${created.id}`);
    } catch (e) {
      return fail(e);
    }
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);
