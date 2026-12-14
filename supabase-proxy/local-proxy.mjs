/**
 * Local reverse proxy for testing SB_URL override.
 *   node supabase-proxy/local-proxy.mjs
 * Then open: http://localhost:8080/?sb=http://127.0.0.1:8787
 */
import http from 'node:http';
import https from 'node:https';

const PORT = Number(process.env.PORT || 8787);
const TARGET = 'qnscwppgljobelplgbkp.supabase.co';

function cors(req, res) {
  const origin = req.headers.origin || '*';
  res.setHeader('Access-Control-Allow-Origin', origin);
  res.setHeader('Access-Control-Allow-Methods', 'GET,HEAD,POST,PUT,PATCH,DELETE,OPTIONS');
  res.setHeader(
    'Access-Control-Allow-Headers',
    req.headers['access-control-request-headers'] ||
      'authorization,apikey,content-type,x-client-info,x-supabase-api-version,accept,prefer,range'
  );
  res.setHeader('Access-Control-Expose-Headers', 'content-range,x-supabase-api-version,preference-applied');
  res.setHeader('Vary', 'Origin');
}

const server = http.createServer((req, res) => {
  cors(req, res);
  if (req.method === 'OPTIONS') {
    res.writeHead(204);
    res.end();
    return;
  }

  const headers = { ...req.headers, host: TARGET };
  delete headers['accept-encoding'];

  const up = https.request(
    {
      hostname: TARGET,
      port: 443,
      path: req.url,
      method: req.method,
      headers,
    },
    (upRes) => {
      const out = { ...upRes.headers };
      // Re-apply CORS (upstream may overwrite)
      cors(req, { setHeader: (k, v) => { out[k.toLowerCase()] = v; } });
      res.writeHead(upRes.statusCode || 502, out);
      upRes.pipe(res);
    }
  );
  up.on('error', (err) => {
    res.writeHead(502, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify({ error: 'proxy_upstream_failed', message: String(err) }));
  });
  req.pipe(up);
});

server.listen(PORT, '127.0.0.1', () => {
  console.log(`Supabase local proxy → https://${TARGET}`);
  console.log(`  http://127.0.0.1:${PORT}`);
  console.log(`App test: http://localhost:8080/?sb=http://127.0.0.1:${PORT}`);
});
