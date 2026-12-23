export default {
  async fetch(request, env) {
    const allowedOrigin = env.ALLOWED_ORIGIN || "https://partha361.github.io";
    const corsHeaders = {
      "Access-Control-Allow-Origin": allowedOrigin,
      "Access-Control-Allow-Methods": "GET, POST, DELETE, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type",
      "Vary": "Origin"
    };

    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: corsHeaders });
    }

    const url = new URL(request.url);
    if (url.pathname !== "/room") {
      return new Response(JSON.stringify({ error: "Not found" }), {
        status: 404,
        headers: { ...corsHeaders, "Content-Type": "application/json" }
      });
    }

    const rawKey = (url.searchParams.get("key") || "").trim();
    if (!rawKey || rawKey.length > 128) {
      return new Response(JSON.stringify({ error: "Valid pass key required" }), {
        status: 400,
        headers: { ...corsHeaders, "Content-Type": "application/json" }
      });
    }

    // Hash the pass key so KV keys don't store plaintext secrets
    const digest = await crypto.subtle.digest(
      "SHA-256",
      new TextEncoder().encode(rawKey)
    );
    const keyHash = Array.from(new Uint8Array(digest))
      .map((b) => b.toString(16).padStart(2, "0"))
      .join("");
    const kvKey = `room:${keyHash}`;

    if (request.method === "GET") {
      const stored = await env.RECALL_ROOMS.get(kvKey, { type: "json" });
      if (!stored) {
        return new Response(JSON.stringify({ exists: false, records: [], stored: [], edits: {} }), {
          status: 200,
          headers: { ...corsHeaders, "Content-Type": "application/json" }
        });
      }
      return new Response(JSON.stringify({ exists: true, ...stored }), {
        status: 200,
        headers: { ...corsHeaders, "Content-Type": "application/json" }
      });
    }

    if (request.method === "POST") {
      let body;
      try {
        body = await request.json();
      } catch {
        return new Response(JSON.stringify({ error: "Invalid JSON" }), {
          status: 400,
          headers: { ...corsHeaders, "Content-Type": "application/json" }
        });
      }

      const existing = (await env.RECALL_ROOMS.get(kvKey, { type: "json" })) || {
        records: [],
        stored: [],
        edits: {}
      };

      const nextPayload = {
        records: Array.isArray(body.records) ? body.records : existing.records,
        stored: Array.isArray(body.stored) ? body.stored : existing.stored,
        edits: body.edits && typeof body.edits === "object" ? body.edits : existing.edits,
        updatedAt: Date.now()
      };

      // Keep rooms for 30 days (adjust as needed)
      await env.RECALL_ROOMS.put(kvKey, JSON.stringify(nextPayload), {
        expirationTtl: 60 * 60 * 24 * 30
      });

      return new Response(JSON.stringify({ ok: true, updatedAt: nextPayload.updatedAt }), {
        status: 200,
        headers: { ...corsHeaders, "Content-Type": "application/json" }
      });
    }

    if (request.method === "DELETE") {
      await env.RECALL_ROOMS.delete(kvKey);
      return new Response(JSON.stringify({ ok: true, deleted: true }), {
        status: 200,
        headers: { ...corsHeaders, "Content-Type": "application/json" }
      });
    }

    return new Response(JSON.stringify({ error: "Method not allowed" }), {
      status: 405,
      headers: { ...corsHeaders, "Content-Type": "application/json" }
    });
  }
};
