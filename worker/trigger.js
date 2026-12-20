// COT board - manual update trigger (Cloudflare Worker, free tier).
// Setup: paste this file in the Cloudflare dashboard worker editor, add a secret
// variable GITHUB_TOKEN = fine-grained PAT (repo touchourdesign/cot-board-cloud,
// permission "Actions" = Read and write), then Deploy.
const REPO = "touchourdesign/cot-board-cloud";
const WORKFLOW = "daily.yml";
const REF = "main";
const ALLOWED_ORIGIN = "https://touchourdesign.github.io";
const COOLDOWN_SEC = 120;

function json(obj, status) {
  return new Response(JSON.stringify(obj), {
    status: status,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      "Access-Control-Allow-Origin": ALLOWED_ORIGIN,
      "Cache-Control": "no-store",
    },
  });
}

export default {
  async fetch(request, env) {
    if (request.method === "OPTIONS") {
      return new Response(null, {
        status: 204,
        headers: {
          "Access-Control-Allow-Origin": ALLOWED_ORIGIN,
          "Access-Control-Allow-Methods": "POST, OPTIONS",
          "Access-Control-Allow-Headers": "Content-Type",
          "Access-Control-Max-Age": "86400",
        },
      });
    }
    if (request.method !== "POST") return json({ ok: false, error: "post_only" }, 405);
    if (!env.GITHUB_TOKEN) return json({ ok: false, error: "not_configured" }, 500);

    const cache = caches.default;
    const key = new Request("https://cot-trigger.example/cooldown");
    const hit = await cache.match(key);
    if (hit) return json({ ok: false, error: "cooldown", retry_after: COOLDOWN_SEC }, 429);

    const res = await fetch(
      "https://api.github.com/repos/" + REPO + "/actions/workflows/" + WORKFLOW + "/dispatches",
      {
        method: "POST",
        headers: {
          "Authorization": "Bearer " + env.GITHUB_TOKEN,
          "Accept": "application/vnd.github+json",
          "User-Agent": "cot-board-trigger",
          "X-GitHub-Api-Version": "2022-11-28",
        },
        body: JSON.stringify({ ref: REF }),
      }
    );
    if (!res.ok) {
      const detail = (await res.text()).slice(0, 160);
      return json({ ok: false, error: "github", status: res.status, detail: detail }, 502);
    }
    await cache.put(key, new Response("1", {
      headers: { "Cache-Control": "max-age=" + COOLDOWN_SEC },
    }));
    return json({ ok: true, queued: true }, 200);
  },
};
