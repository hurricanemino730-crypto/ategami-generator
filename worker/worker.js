// 宛紙メーカー用の中継サーバー（Cloudflare Workers）
// 会社の OpenAI API キーはここ（Secrets）にだけ置き、サイトには入れません。
//
// 設定（Cloudflare の画面で登録）
//   OPENAI_API_KEY  … Secret。会社の OpenAI API キー
//   OPENAI_MODEL    … 変数（任意）。使うモデル名。未設定なら gpt-5
//   ALLOWED_ORIGINS … 変数（任意）。呼び出しを許すサイトのURL（カンマ区切り）。
//                      未設定なら https://hurricanemino730-crypto.github.io
const DEFAULT_ORIGINS = ["https://hurricanemino730-crypto.github.io"];
const MAX_BODY = 20 * 1024 * 1024; // 20MB

export default {
  async fetch(request, env) {
    const origin = request.headers.get("Origin") || "";
    const allowed = (env.ALLOWED_ORIGINS ? env.ALLOWED_ORIGINS.split(",").map((s) => s.trim()) : DEFAULT_ORIGINS);
    const originOk = allowed.includes(origin);
    const cors = {
      "Access-Control-Allow-Origin": originOk ? origin : "null",
      "Access-Control-Allow-Methods": "POST, OPTIONS",
      "Access-Control-Allow-Headers": "content-type",
      "Access-Control-Max-Age": "86400",
      Vary: "Origin",
    };
    const reply = (obj, status = 200) =>
      new Response(JSON.stringify(obj), { status, headers: { ...cors, "content-type": "application/json" } });

    if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
    if (request.method !== "POST") return reply({ error: { message: "POST only" } }, 405);
    if (!originOk) return reply({ error: { message: "このサイトからは使えません" } }, 403);
    if (!env.OPENAI_API_KEY) return reply({ error: { message: "サーバーにAPIキーが設定されていません" } }, 500);

    const len = Number(request.headers.get("content-length") || 0);
    if (len > MAX_BODY) return reply({ error: { message: "ファイルが大きすぎます" } }, 413);

    let input;
    try { input = await request.json(); } catch { return reply({ error: { message: "不正なリクエストです" } }, 400); }
    if (!Array.isArray(input.messages) || input.messages.length === 0) {
      return reply({ error: { message: "不正なリクエストです" } }, 400);
    }

    // 許可する項目だけを OpenAI に渡す（モデルはここで固定）
    const body = { model: env.OPENAI_MODEL || "gpt-5", messages: input.messages };
    if (input.response_format) body.response_format = input.response_format;

    const upstream = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: { "content-type": "application/json", authorization: `Bearer ${env.OPENAI_API_KEY}` },
      body: JSON.stringify(body),
    });
    return new Response(upstream.body, {
      status: upstream.status,
      headers: { ...cors, "content-type": upstream.headers.get("content-type") || "application/json" },
    });
  },
};
