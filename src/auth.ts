import { PublicClientApplication, type ICachePlugin } from "@azure/msal-node";
import { promises as fsp, readFileSync } from "node:fs";
import path from "node:path";
import os from "node:os";
import { fileURLToPath } from "node:url";

// Delegated, user-consentable Microsoft Graph scopes. None of these require an
// admin to consent, so every user can sign in on their own.
export const SCOPES = ["User.Read", "Mail.Read", "Mail.Send", "Calendars.ReadWrite"];

// The MSAL token cache (incl. refresh token) is persisted per-user in the home
// directory — never in the repo. This is what makes "log in once" work.
const CACHE_DIR = path.join(os.homedir(), ".outlook-mcp");
const CACHE_PATH = path.join(CACHE_DIR, "msal-cache.json");

const cachePlugin: ICachePlugin = {
  beforeCacheAccess: async (ctx) => {
    try {
      ctx.tokenCache.deserialize(await fsp.readFile(CACHE_PATH, "utf8"));
    } catch {
      // No cache yet — first run.
    }
  },
  afterCacheAccess: async (ctx) => {
    if (ctx.cacheHasChanged) {
      await fsp.mkdir(CACHE_DIR, { recursive: true });
      await fsp.writeFile(CACHE_PATH, ctx.tokenCache.serialize(), "utf8");
    }
  },
};

function loadConfig(): { clientId: string; tenantId: string } {
  // config.json sits at the repo root (one level above dist/ or src/).
  const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
  let file: { clientId?: string; tenantId?: string } = {};
  try {
    file = JSON.parse(readFileSync(path.join(root, "config.json"), "utf8"));
  } catch {
    // fall through to env vars
  }
  const clientId = process.env.AZURE_CLIENT_ID || file.clientId;
  const tenantId = process.env.AZURE_TENANT_ID || file.tenantId || "common";
  if (!clientId || clientId === "YOUR_CLIENT_ID") {
    throw new Error(
      "clientId が未設定です。Entra アプリ登録の Application (client) ID を config.json に設定してください。"
    );
  }
  return { clientId, tenantId };
}

let pca: PublicClientApplication | null = null;
function getPca(): PublicClientApplication {
  if (pca) return pca;
  const { clientId, tenantId } = loadConfig();
  pca = new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
    cache: { cachePlugin },
  });
  return pca;
}

/** Silent token acquisition for the MCP server. Never prompts interactively. */
export async function getAccessToken(): Promise<string> {
  const app = getPca();
  const accounts = await app.getTokenCache().getAllAccounts();
  if (accounts.length === 0) {
    throw new Error(
      "未ログインです。このプロジェクトのフォルダで `npm run login` を一度だけ実行してください。"
    );
  }
  const result = await app.acquireTokenSilent({ account: accounts[0], scopes: SCOPES });
  if (!result) {
    throw new Error("トークンの更新に失敗しました。`npm run login` を再実行してください。");
  }
  return result.accessToken;
}

/** Interactive device-code login. Run once from a terminal via `npm run login`. */
export async function login(): Promise<void> {
  const app = getPca();
  const result = await app.acquireTokenByDeviceCode({
    scopes: SCOPES,
    deviceCodeCallback: (info) => {
      // Safe to write to stdout here: this runs in `npm run login`, not the MCP
      // stdio channel.
      console.log("\n" + info.message + "\n");
    },
  });
  if (!result) throw new Error("デバイスコード認証に失敗しました。");
  console.log(`ログイン成功: ${result.account?.username ?? "(unknown account)"}`);
}
