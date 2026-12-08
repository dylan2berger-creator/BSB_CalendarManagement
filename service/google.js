'use strict';
// Google Sheets API access as a service account (no Google user account).
// Credentials: the service account's JSON key, from GOOGLE_SERVICE_ACCOUNT_JSON
// (the JSON itself) or GOOGLE_APPLICATION_CREDENTIALS (a path to it).
const fs = require('fs');
const crypto = require('crypto');
const { fromApi, READ_FIELDS } = require('./model');
const { httpSync } = require('./host');

const SCOPE = 'https://www.googleapis.com/auth/spreadsheets';

function credentials(env) {
  const raw = env.GOOGLE_SERVICE_ACCOUNT_JSON ||
    (env.GOOGLE_APPLICATION_CREDENTIALS ? fs.readFileSync(env.GOOGLE_APPLICATION_CREDENTIALS, 'utf8') : '');
  if (!raw) throw new Error('No Google credentials: set GOOGLE_SERVICE_ACCOUNT_JSON or GOOGLE_APPLICATION_CREDENTIALS.');
  const c = JSON.parse(raw);
  if (!c.client_email || !c.private_key) throw new Error('The Google credentials are not a service account key (client_email/private_key missing).');
  return c;
}

function b64url(s) { return Buffer.from(s).toString('base64').replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_'); }

class Sheets {
  constructor(env) {
    this.env = env;
    this.creds = credentials(env);
    this.base = (env.GOOGLE_SHEETS_BASE || 'https://sheets.googleapis.com').replace(/\/$/, '');
    this.token = null;
    this.tokenExp = 0;
  }

  async accessToken() {
    if (this.token && Date.now() < this.tokenExp - 5 * 60 * 1000) return this.token;
    const now = Math.floor(Date.now() / 1000);
    const aud = this.creds.token_uri || 'https://oauth2.googleapis.com/token';
    const unsigned = b64url(JSON.stringify({ alg: 'RS256', typ: 'JWT' })) + '.' +
      b64url(JSON.stringify({ iss: this.creds.client_email, scope: SCOPE, aud: aud, iat: now, exp: now + 3600 }));
    const sig = crypto.createSign('RSA-SHA256').update(unsigned).sign(this.creds.private_key);
    const jwt = unsigned + '.' + sig.toString('base64').replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_');
    const res = await fetch(aud, {
      method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: 'grant_type=' + encodeURIComponent('urn:ietf:params:oauth:grant-type:jwt-bearer') + '&assertion=' + jwt,
    });
    const body = await res.text();
    if (!res.ok) throw new Error('Google sign-in failed (' + res.status + '): ' + body.substring(0, 300));
    const j = JSON.parse(body);
    this.token = j.access_token;
    this.tokenExp = Date.now() + (j.expires_in || 3600) * 1000;
    return this.token;
  }

  /** Whole workbook (values, display text, number types) -> model Spreadsheet. */
  async read(id) {
    const url = this.base + '/v4/spreadsheets/' + encodeURIComponent(id) +
      '?includeGridData=true&fields=' + encodeURIComponent(READ_FIELDS);
    const res = await fetch(url, { headers: { Authorization: 'Bearer ' + await this.accessToken() } });
    const body = await res.text();
    if (res.status === 403 || res.status === 404) {
      throw new Error('Cannot open the workbook (' + res.status + '). Share it with ' + this.creds.client_email + ' as an editor.');
    }
    if (!res.ok) throw new Error('Reading the workbook failed (' + res.status + '): ' + body.substring(0, 300));
    return fromApi(JSON.parse(body));
  }

  /** Blocking write of the workbook's queued changes (used mid-run). */
  commitSync(book, token) {
    const ops = book.drainOps();
    if (!ops.length) return;
    const r = httpSync([{
      url: this.base + '/v4/spreadsheets/' + encodeURIComponent(book.id) + ':batchUpdate', method: 'post',
      headers: { Authorization: 'Bearer ' + token }, contentType: 'application/json',
      payload: JSON.stringify({ requests: ops }),
    }])[0];
    if (r.error || r.code < 200 || r.code >= 300) {
      throw new Error('Writing to the workbook failed (' + (r.error || r.code + ': ' + String(r.body).substring(0, 300)) + ')');
    }
  }
}

module.exports = { Sheets, credentials };
