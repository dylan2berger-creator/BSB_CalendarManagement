'use strict';
// Child process: reads a JSON array of requests on stdin, sends them in
// parallel, writes a JSON array of {code, body} or {error} to stdout. The sync
// logic expects blocking HTTP (as in Apps Script); host.js gets that by running
// this file with execFileSync.
const TIMEOUT_MS = 60 * 1000;

let input = '';
process.stdin.setEncoding('utf8');
process.stdin.on('data', function (c) { input += c; });
process.stdin.on('end', async function () {
  const reqs = JSON.parse(input);
  const out = await Promise.all(reqs.map(async function (r) {
    try {
      const headers = Object.assign({}, r.headers || {});
      if (r.contentType) headers['Content-Type'] = r.contentType;
      const res = await fetch(r.url, {
        method: String(r.method || 'GET').toUpperCase(), headers: headers,
        body: r.payload === undefined ? undefined : r.payload,
        signal: AbortSignal.timeout(TIMEOUT_MS),
      });
      return { code: res.status, body: await res.text() };
    } catch (e) {
      return { error: (e && e.cause && e.cause.message) || (e && e.message) || String(e) };
    }
  }));
  process.stdout.write(JSON.stringify(out));
});
