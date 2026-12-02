/**
 * Cloudflare Worker Edge Proxy para Pizarra Digital & Cuaderno de Envases (Planta Minalba RP06).
 *
 * Responsabilidades:
 * 1. Sirve /static/* y /favicon.ico directamente desde Cloudflare Workers Static Assets (edge CDN),
 *    reduciendo carga en Render y acelerando los ~11 MB de archivos OCR (Tesseract/ZXing/AVIF).
 * 2. Hace Bypass estricto de caché en rutas dinámicas (/, /cuaderno, /login, /logout, /api/*).
 * 3. Transmite Server-Sent Events (/api/stream) en streaming sin buffering en memoria.
 * 4. Valida Same-Origin en el borde, reescribe Location de redirecciones del origen y preserva Set-Cookie.
 * 5. Inyecta X-Origin-Secret (si está configurado como secret) para bloquear accesos directos al origen.
 */

const STATIC_SECURITY_HEADERS = {
  "Cache-Control": "public, max-age=604800, stale-while-revalidate=86400",
  "X-Content-Type-Options": "nosniff",
  "Cross-Origin-Resource-Policy": "same-origin",
  "Referrer-Policy": "strict-origin-when-cross-origin",
};

const HOP_BY_HOP_HEADERS = new Set([
  "connection",
  "keep-alive",
  "proxy-authenticate",
  "proxy-authorization",
  "te",
  "trailer",
  "transfer-encoding",
  "upgrade",
]);

function isStaticPath(pathname) {
  return pathname.startsWith("/static/") || pathname === "/favicon.ico";
}

function isMutatingMethod(method) {
  return method === "POST" || method === "PUT" || method === "PATCH" || method === "DELETE";
}

function rewriteSameOriginUrl(headerValue, workerOrigin, targetOrigin) {
  try {
    const parsed = new URL(headerValue);
    if (parsed.origin === workerOrigin) {
      return targetOrigin + parsed.pathname + parsed.search + parsed.hash;
    }
  } catch {
    return null;
  }
  return null;
}

export default {
  async fetch(request, env, ctx) {
    const incomingUrl = new URL(request.url);
    const originBase = (env.ORIGIN_URL || "https://pizarra-envasado-minalba.onrender.com").replace(/\/+$/, "");
    const originUrl = new URL(originBase);
    const method = request.method.toUpperCase();
    const pathname = incomingUrl.pathname;

    // 1) Estáticos (/static/* y /favicon.ico): primero Workers Static Assets, luego caché edge sin cookies
    if ((method === "GET" || method === "HEAD") && isStaticPath(pathname)) {
      if (env.ASSETS) {
        const assetReq = new Request(incomingUrl.toString(), {
          method,
          headers: {
            "Accept": request.headers.get("Accept") || "*/*",
            "Accept-Encoding": request.headers.get("Accept-Encoding") || "",
            "If-None-Match": request.headers.get("If-None-Match") || "",
            "If-Modified-Since": request.headers.get("If-Modified-Since") || "",
          },
        });
        const assetResp = await env.ASSETS.fetch(assetReq);
        if (assetResp.status !== 404) {
          const headers = new Headers(assetResp.headers);
          for (const [k, v] of Object.entries(STATIC_SECURITY_HEADERS)) {
            headers.set(k, v);
          }
          headers.set("X-Edge-Cache", "workers-static-assets");
          return new Response(assetResp.body, {
            status: assetResp.status,
            statusText: assetResp.statusText,
            headers,
          });
        }
      }

      const cache = caches.default;
      const cacheKey = new Request(incomingUrl.origin + pathname + incomingUrl.search, { method: "GET" });
      const cached = await cache.match(cacheKey);
      if (cached) {
        const hitHeaders = new Headers(cached.headers);
        hitHeaders.set("X-Edge-Cache", "hit");
        return new Response(method === "HEAD" ? null : cached.body, {
          status: cached.status,
          statusText: cached.statusText,
          headers: hitHeaders,
        });
      }

      const staticTarget = new URL(pathname + incomingUrl.search, originUrl);
      const staticHeaders = new Headers({
        "Accept": request.headers.get("Accept") || "*/*",
        "Accept-Encoding": request.headers.get("Accept-Encoding") || "br, gzip",
      });
      if (env.ORIGIN_SECRET) {
        staticHeaders.set("X-Origin-Secret", env.ORIGIN_SECRET);
      }
      const staticResp = await fetch(staticTarget.toString(), {
        method: "GET",
        headers: staticHeaders,
        cf: { cacheEverything: true, cacheTtl: 604800 },
      });
      const outHeaders = new Headers(staticResp.headers);
      outHeaders.delete("Set-Cookie");
      if (staticResp.status === 200) {
        for (const [k, v] of Object.entries(STATIC_SECURITY_HEADERS)) {
          outHeaders.set(k, v);
        }
        outHeaders.set("X-Edge-Cache", "miss-stored");
        const toCache = new Response(staticResp.body, {
          status: staticResp.status,
          statusText: staticResp.statusText,
          headers: outHeaders,
        });
        ctx.waitUntil(cache.put(cacheKey, toCache.clone()));
        return method === "HEAD"
          ? new Response(null, { status: toCache.status, statusText: toCache.statusText, headers: outHeaders })
          : toCache;
      }
      return new Response(method === "HEAD" ? null : staticResp.body, {
        status: staticResp.status,
        statusText: staticResp.statusText,
        headers: outHeaders,
      });
    }

    // 2) Defensa anti-CSRF Same-Origin en el borde antes de tocar Render
    const incomingOrigin = request.headers.get("Origin");
    if (isMutatingMethod(method) && incomingOrigin) {
      if (incomingOrigin === "null" || incomingOrigin !== incomingUrl.origin) {
        console.warn(JSON.stringify({ event: "edge_csrf_origin_blocked", path: pathname, origin: incomingOrigin }));
        return new Response(JSON.stringify({ error: "Origen no autorizado." }), {
          status: 403,
          headers: {
            "Content-Type": "application/json; charset=utf-8",
            "Cache-Control": "no-store",
          },
        });
      }
    }

    // 3) Construir petición hacia el origen Render (bypass total de caché)
    const targetUrl = new URL(pathname + incomingUrl.search, originUrl);
    const forwardHeaders = new Headers();
    for (const [key, value] of request.headers.entries()) {
      const low = key.toLowerCase();
      if (HOP_BY_HOP_HEADERS.has(low) || low === "host") {
        continue;
      }
      if (low === "origin") {
        if (value === incomingUrl.origin) {
          forwardHeaders.set("Origin", originUrl.origin);
        } else {
          forwardHeaders.set("Origin", value);
        }
        continue;
      }
      if (low === "referer") {
        const rewritten = rewriteSameOriginUrl(value, incomingUrl.origin, originUrl.origin);
        forwardHeaders.set("Referer", rewritten || value);
        continue;
      }
      forwardHeaders.set(key, value);
    }

    forwardHeaders.set("X-Forwarded-Proto", "https");
    forwardHeaders.set("X-Forwarded-Host", incomingUrl.host);
    if (env.ORIGIN_SECRET) {
      forwardHeaders.set("X-Origin-Secret", env.ORIGIN_SECRET);
    }

    const clientIp = request.headers.get("CF-Connecting-IP");
    if (clientIp) {
      forwardHeaders.set("Cf-Connecting-Ip", clientIp);
    }
    const cfRay = request.headers.get("CF-Ray");
    if (cfRay) {
      forwardHeaders.set("Cf-Ray", cfRay);
    }

    const hasBody = method !== "GET" && method !== "HEAD";
    const upstreamReq = new Request(targetUrl.toString(), {
      method,
      headers: forwardHeaders,
      body: hasBody ? request.body : undefined,
      redirect: "manual",
    });

    let upstreamResp;
    try {
      upstreamResp = await fetch(upstreamReq);
    } catch (err) {
      console.error(JSON.stringify({ event: "origin_fetch_error", path: pathname, message: String(err) }));
      return new Response(
        JSON.stringify({ error: "El servidor de origen no respondió temporalmente. Intenta en unos segundos." }),
        {
          status: 502,
          headers: {
            "Content-Type": "application/json; charset=utf-8",
            "Cache-Control": "no-store",
            "Retry-After": "10",
          },
        }
      );
    }

    // 4) Reescribir cabecera Location si apunta al host de Render, preservando Set-Cookie y streaming SSE
    const respHeaders = new Headers(upstreamResp.headers);
    const location = respHeaders.get("Location");
    if (location && location.startsWith(originUrl.origin)) {
      respHeaders.set("Location", incomingUrl.origin + location.slice(originUrl.origin.length));
    }

    if (!isStaticPath(pathname) && !respHeaders.has("Cache-Control")) {
      respHeaders.set("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0");
    }
    if (isStaticPath(pathname) && upstreamResp.status === 200) {
      respHeaders.set("X-Edge-Cache", "origin-static");
    } else {
      respHeaders.set("X-Edge-Cache", "bypass");
    }

    return new Response(upstreamResp.body, {
      status: upstreamResp.status,
      statusText: upstreamResp.statusText,
      headers: respHeaders,
    });
  },
};
