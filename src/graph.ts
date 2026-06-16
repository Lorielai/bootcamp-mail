const BASE = "https://graph.microsoft.com/v1.0";

/** Thin Microsoft Graph REST helper. Throws on non-2xx with the response body. */
export async function graph(
  method: string,
  apiPath: string,
  token: string,
  body?: unknown
): Promise<any> {
  const res = await fetch(`${BASE}${apiPath}`, {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    body: body !== undefined ? JSON.stringify(body) : undefined,
  });

  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error(`Graph ${method} ${apiPath} → ${res.status} ${res.statusText}: ${text}`);
  }

  if (res.status === 204) return null;
  const contentType = res.headers.get("content-type") ?? "";
  return contentType.includes("application/json") ? res.json() : res.text();
}
