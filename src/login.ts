import { login } from "./auth.js";

login()
  .then(() => process.exit(0))
  .catch((e: unknown) => {
    const msg = e instanceof Error ? e.message : String(e);
    console.error("ログイン失敗:", msg);
    process.exit(1);
  });
