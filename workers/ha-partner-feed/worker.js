/**
 * Cloudflare Worker: HousingAnywhere Partner Feed & Booking Webhook Gateway
 *
 * Routes:
 *   GET  /feed.json  -> Serves live HousingAnywhere Partner JSON feed (Bearer token optional via HA_FEED_TOKEN secret)
 *   POST /webhook    -> Receives HousingAnywhere booking webhooks (`after_booking_paid`, etc.) and forwards to n8n
 *   GET  /cal/:file  -> Proxies per-room anonymous .ics feeds (ke1.ics .. ke4.ics, lichtenraderdamm80.ics)
 */

const GITHUB_RAW_BASE = "https://raw.githubusercontent.com/kylasam/homelyo/main";

export default {
  async fetch(request, env) {
    const url = new URL(request.url);

    // 1. HousingAnywhere Partner JSON Feed (Bearer-protected if HA_FEED_TOKEN secret is set)
    if (request.method === "GET" && (url.pathname === "/feed.json" || url.pathname === "/")) {
      if (env.HA_FEED_TOKEN) {
        const auth = request.headers.get("Authorization") || "";
        if (auth !== `Bearer ${env.HA_FEED_TOKEN}`) {
          return new Response(JSON.stringify({ error: "Unauthorized" }), {
            status: 401,
            headers: { "Content-Type": "application/json" },
          });
        }
      }
      const upstream = await fetch(`${GITHUB_RAW_BASE}/feeds/housinganywhere_feed.json`, {
        cf: { cacheTtl: 300, cacheEverything: true },
      });
      if (!upstream.ok) {
        return new Response(JSON.stringify({ error: "Upstream feed unavailable" }), {
          status: 502,
          headers: { "Content-Type": "application/json" },
        });
      }
      return new Response(await upstream.text(), {
        status: 200,
        headers: {
          "Content-Type": "application/json; charset=utf-8",
          "Cache-Control": "public, max-age=300",
        },
      });
    }

    // 2. HousingAnywhere Booking Webhook Receiver -> forwards to n8n workflow
    if (request.method === "POST" && url.pathname === "/webhook") {
      if (env.HA_WEBHOOK_TOKEN) {
        const auth = request.headers.get("Authorization") || "";
        if (auth !== `Bearer ${env.HA_WEBHOOK_TOKEN}`) {
          return new Response(JSON.stringify({ error: "Unauthorized" }), {
            status: 401,
            headers: { "Content-Type": "application/json" },
          });
        }
      }
      const rawBody = await request.text();
      if (env.N8N_HA_WEBHOOK_URL) {
        await fetch(env.N8N_HA_WEBHOOK_URL, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: rawBody,
        });
      }
      return new Response(JSON.stringify({ ok: true, received: true }), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      });
    }

    // 3. Per-room iCal proxy (/cal/ke1.ics .. /cal/lichtenraderdamm80.ics)
    if (request.method === "GET" && url.pathname.startsWith("/cal/") && url.pathname.endsWith(".ics")) {
      const file = url.pathname.slice(5);
      if (!/^[a-z0-9_-]+\.ics$/i.test(file)) {
        return new Response("Not Found", { status: 404 });
      }
      const upstream = await fetch(`${GITHUB_RAW_BASE}/cal/${file}`, {
        cf: { cacheTtl: 300, cacheEverything: true },
      });
      if (!upstream.ok) {
        return new Response("Not Found", { status: 404 });
      }
      return new Response(await upstream.text(), {
        status: 200,
        headers: {
          "Content-Type": "text/calendar; charset=utf-8",
          "Cache-Control": "public, max-age=300",
        },
      });
    }

    return new Response("Not Found", { status: 404 });
  },
};
