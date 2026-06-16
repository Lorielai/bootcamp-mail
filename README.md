# outlook-mcp

Outlook / Microsoft 365 の **メールとカレンダー**を Claude Code から操作できる MCP サーバーです。
Microsoft Graph API を使い、**device code（デバイスコード）認証**で「初回に1回だけサインインすれば、あとは誰でも使える」構成になっています。

- ✅ **client secret 不要**（public client + device code）。だからこのリポジトリを公開しても安全。
- ✅ **multi-tenant 対応**。社内・社外どの組織のアカウントでもサインインできる。
- ✅ トークンは各ユーザーのホーム（`~/.outlook-mcp`）に保存。リポジトリには入らない。

## 使えるツール

| ツール | 説明 |
| --- | --- |
| `whoami` | サインイン中のユーザー確認（認証チェック） |
| `list_messages` | メールの一覧 / 全文検索 |
| `get_message` | メール本文の取得 |
| `send_mail` | メール送信 |
| `create_draft` | 下書き作成 |
| `list_events` | カレンダー予定の取得 |
| `create_event` | 予定の作成 |

---

## セットアップ（公開者が最初に1回だけ）

### 1. Entra ID（Azure AD）にアプリを登録する

1. [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations** → **New registration**
2. 名前を入力（例: `outlook-mcp`）
3. **Supported account types** で
   **「Accounts in any organizational directory (Any Microsoft Entra ID tenant - Multitenant)」** を選ぶ
4. Redirect URI は空のままで **Register**
5. 登録後の **Overview** で **Application (client) ID** をコピー
6. 左メニュー **Authentication** →
   - **Advanced settings** の **Allow public client flows** を **Yes** にして保存
   （device code 認証に必須）
7. 左メニュー **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions** で次を追加:
   - `User.Read`
   - `Mail.Read`
   - `Mail.Send`
   - `Calendars.ReadWrite`

   > これらはすべて **ユーザー同意が可能** な権限です。組織管理者の同意が無くても、各ユーザーがサインイン時に自分で同意できます。

### 2. client ID をリポジトリに設定

`config.json` の `clientId` を、手順 1 で控えた値に書き換えてコミットします（client ID は秘密情報ではないので公開して問題ありません）。

```json
{
  "clientId": "ここに Application (client) ID",
  "tenantId": "common"
}
```

`tenantId` は通常 `common`（multi-tenant）のままで OK。自社テナント限定にしたい場合はテナント ID を入れます。

---

## 利用者の手順（各 PC で1回ずつ）

```bash
git clone https://github.com/<your-account>/outlook-mcp.git
cd outlook-mcp
npm install        # 依存導入と同時に dist/ がビルドされます
npm run login      # ← 初回ログイン（device code）。1回だけ
```

`npm run login` を実行すると次のようなメッセージが出ます:

```
To sign in, use a web browser to open the page https://microsoft.com/devicelogin
and enter the code XXXXXXXXX to authenticate.
```

ブラウザでそのページを開き、コードを入力 → Microsoft アカウントでサインイン → 権限に同意。
成功するとトークンが `~/.outlook-mcp` に保存され、以降は自動更新されます（= ログインは初回のみ）。

### Claude Code に登録

このフォルダを Claude Code で開けば、同梱の `.mcp.json` を検知して `outlook` サーバーの有効化を確認してきます。承認すれば完了です。

手動で登録する場合:

```bash
claude mcp add outlook -- node /absolute/path/to/outlook-mcp/dist/index.js
```

登録後、Claude に「未読メールを5件教えて」「明日10時に田中さんと打合せを入れて」などと頼めば動きます。
まず `whoami` を呼ばせると認証確認になります。

---

## セキュリティ / 設計メモ

- **secret を含みません。** device code（public client）方式のため client secret 不要。公開リポジトリ向けの設計です。
- **委任（delegated）権限**のみ。各ユーザーは「自分のメールボックス」にしかアクセスできません（他人のメールは見えません）。
- **トークンの保存場所**は各ユーザーの `~/.outlook-mcp/msal-cache.json`。リポジトリや共有サーバーには置きません。
- ログアウトしたい場合はこのファイルを削除してください。

## 開発

```bash
npm run build   # TypeScript → dist
npm start       # MCP サーバーを直接起動（デバッグ用）
```

## License

MIT
