/**
 * Cloudflare Worker — reverse proxy to Supabase (bypass corporate blocks on *.supabase.co).
 *
 * Deploy (dashboard):
 *  1. https://dash.cloudflare.com → Workers & Pages → Create Worker
 *  2. Paste this file → Deploy
 *  3. Copy the workers.dev URL (e.g. https://perf-logistica-sb.USER.workers.dev)
 *  4. Open the app with ?sb=https://perf-logistica-sb.USER.workers.dev
 *
 * Or: npx wrangler deploy (from this folder, with wrangler.toml).
 */
const TARGET = 'https://qnscwppgljobelplgbkp.supabase.co';

function corsHeaders(request) {
  const origin = request.headers.get('Origin') || '*';
  return {
    'Access-Control-Allow-Origin': origin,
    'Access-Control-Allow-Methods': 'GET,HEAD,POST,PUT,PATCH,DELETE,OPTIONS',
    'Access-Control-Allow-Headers':
      request.headers.get('Access-Control-Request-Headers') ||
      'authorization,apikey,content-type,x-client-info,x-supabase-api-version,accept,prefer,range',
    'Access-Control-Expose-Headers':
      'content-range,x-supabase-api-version,preference-applied',
    'Access-Control-Max-Age': '86400',
    Vary: 'Origin',
  };
}

export default {
  async fetch(request) {
    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers: corsHeaders(request) });
    }

    const incoming = new URL(request.url);
    const target = new URL(incoming.pathname + incoming.search, TARGET);

    const headers = new Headers(request.headers);
    headers.delete('host');
    headers.set('Host', new URL(TARGET).host);

    const init = {
      method: request.method,
      headers,
      redirect: 'manual',
    };
    if (request.method !== 'GET' && request.method !== 'HEAD') {
      init.body = request.body;
      // @ts-ignore — Workers duplex for streaming bodies
      init.duplex = 'half';
    }

    let upstream;
    try {
      upstream = await fetch(target.toString(), init);
    } catch (err) {
      return new Response(JSON.stringify({ error: 'proxy_upstream_failed', message: String(err) }), {
        status: 502,
        headers: { 'Content-Type': 'application/json', ...corsHeaders(request) },
      });
    }

    const outHeaders = new Headers(upstream.headers);
    const cors = corsHeaders(request);
    Object.entries(cors).forEach(([k, v]) => outHeaders.set(k, v));

    return new Response(upstream.body, {
      status: upstream.status,
      statusText: upstream.statusText,
      headers: outHeaders,
    });
  },
};
