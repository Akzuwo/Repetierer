import html from '../web/index.html';
import css from '../web/survey.css';
import js from '../web/survey.js';
import {mailStatus,sendMail} from './mail.js';
import {isLegacyEmail, isSluzEmail} from './sluz.js';

const BASE = '/app/services/repetierer/';
const DAY = 86400000;
const headers = {
  'Cache-Control': 'no-store, no-transform',
  'Content-Security-Policy': "default-src 'none'; script-src 'self'; style-src 'self'; font-src 'self'; connect-src 'self'; img-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'",
  'Referrer-Policy': 'no-referrer',
  'X-Content-Type-Options': 'nosniff',
  'Permissions-Policy': 'camera=(), microphone=(), geolocation=()',
  'Strict-Transport-Security': 'max-age=31536000'
};

function json(data, status = 200) {
  return new Response(JSON.stringify({ success: status < 400, ...data }), { status, headers: { ...headers, 'Content-Type': 'application/json; charset=utf-8' } });
}
function fail(status, error) { throw Object.assign(new Error(error), { status, publicCode: error }); }
export async function hash(value) {
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value))), x => x.toString(16).padStart(2, '0')).join('');
}
export function normalizeName(value) {
  return value.normalize('NFKC').replace(/\p{Cf}/gu, '').trim().replace(/\s+/gu, ' ').toLocaleLowerCase('de-CH');
}
function text(value, max, required = false) {
  if (typeof value !== 'string' || value.length > max || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value) || (required && !value.trim())) fail(400, 'invalid_input');
  return value.trim();
}
async function body(request,limit=32768) {
  if (!request.headers.get('Content-Type')?.startsWith('application/json')) fail(415, 'json_required');
  const reader = request.body?.getReader();
  if (!reader) fail(400, 'invalid_input');
  let size = 0;
  const parts = [];
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.byteLength;
    if (size > limit) { await reader.cancel(); fail(413, 'payload_too_large'); }
    parts.push(value);
  }
  const bytes = new Uint8Array(size);
  let offset = 0;
  for (const part of parts) { bytes.set(part, offset); offset += part.length; }
  let data;
  try { data = JSON.parse(new TextDecoder().decode(bytes)); } catch { fail(400, 'invalid_json'); }
  if (!data || Array.isArray(data) || typeof data !== 'object') fail(400, 'invalid_input');
  return data;
}
async function teacher(request, env) {
  const token = request.headers.get('Authorization')?.match(/^Bearer (rt_[A-Za-z0-9_-]{43})$/)?.[1];
  if (!token) fail(401, 'unauthorized');
  const row = await env.DB.prepare('SELECT id FROM teachers WHERE token_hash = ? AND revoked_at IS NULL AND expires_at > ?').bind(await hash(token), Date.now()).first();
  if (!row) fail(401, 'unauthorized');
  return row.id;
}
async function ownedRound(env, id, owner) {
  const row = await env.DB.prepare('SELECT * FROM rounds WHERE id = ? AND teacher_id = ? AND expires_at > ?').bind(id, owner, Date.now()).first();
  if (!row) fail(404, 'round_not_found');
  return row;
}
function open(round) { return !round.closed_at && round.deadline > Date.now() && round.expires_at > Date.now(); }

async function route(request, env) {
  const url = new URL(request.url);
  if (!url.pathname.startsWith(BASE)) return json({ error: 'not_found' }, 404);
  const path = url.pathname.slice(BASE.length);
  if (request.method === 'GET' && ['', 'survey.css', 'survey.js', 'fonts/Geist-Variable.woff2'].includes(path)) {
    if (path.startsWith('fonts/')) {
      const asset = await env.ASSETS.fetch(new Request(new URL('/' + path, url), request));
      return new Response(asset.body, {status:asset.status, headers:{...headers, 'Content-Type':'font/woff2', 'Cache-Control':'public, max-age=86400'}});
    }
    return new Response(path === '' ? html : path.endsWith('.css') ? css : js, {headers:{...headers, 'Content-Type':path === '' ? 'text/html; charset=utf-8' : path.endsWith('.css') ? 'text/css; charset=utf-8' : 'application/javascript; charset=utf-8'}});
  }
  if (path === 'api/health' && request.method === 'GET') {
    await env.DB.prepare('SELECT 1 FROM teachers LIMIT 1').first();
    return json({ service: 'repetierer-assessment' });
  }
  const publicMatch = path.match(/^api\/public\/rounds\/([a-f0-9-]{36})(\/responses)?$/);
  const personal = path === 'api/public/invitation' || path === 'api/public/invitation/responses';
  if (publicMatch || personal) {
    const secret = request.headers.get('X-Repetierer-Invitation');
    if (personal && !/^[A-Za-z0-9_-]{43}$/.test(secret || '')) fail(404, 'round_not_found');
    const invitationHash = personal ? await hash(secret) : null;
    const round = personal
      ? await env.DB.prepare('SELECT r.* FROM invitations i JOIN rounds r ON r.id=i.round_id WHERE i.token_hash=? AND r.expires_at>?').bind(invitationHash, Date.now()).first()
      : await env.DB.prepare('SELECT * FROM rounds WHERE id = ? AND expires_at > ?').bind(publicMatch[1], Date.now()).first();
    if (!round) fail(404, 'round_not_found');
    const id = round.id;
    const sluzOnly = personal || round.sluz_only === 1;
    const submitting = path.endsWith('/responses');
    if (!submitting && request.method === 'GET') return json({round:{ ...(personal ? {} : {id}), sluzOnly, title:round.title, criteria:JSON.parse(round.criteria), deadline:new Date(round.deadline).toISOString(), expiresAt:new Date(round.expires_at).toISOString(), closed:!open(round) }});
    if (submitting && request.method === 'POST') {
      const origin = request.headers.get('Origin');
      if (origin && origin !== url.origin) fail(403, 'origin_denied');
      if (!open(round)) fail(410, 'round_closed');
      const data = await body(request);
      const name = personal ? 'Persönliche Einladung' : text(data.name, 200, true);
      if (!normalizeName(name)) fail(400, 'invalid_input');
      const email = text(data.email, 254, true).toLowerCase();
      if (!(sluzOnly ? isSluzEmail(email) : isLegacyEmail(email))) fail(400, 'invalid_email');
      if (!/^[A-Za-z0-9_-]{32,100}$/.test(data.browserToken || '')) fail(400, 'invalid_browser_token');
      const criteria = JSON.parse(round.criteria);
      if (!data.answers || typeof data.answers !== 'object' || Array.isArray(data.answers) || Object.keys(data.answers).length !== criteria.length) fail(400, 'invalid_answers');
      const answers = {};
      for (const criterion of criteria) {
        const value = data.answers[criterion.id];
        if (!Number.isInteger(value) || value < 1 || value > 5) fail(400, 'invalid_answers');
        answers[criterion.id] = value;
      }
      const additionalQuality = text(data.additionalQuality ?? '', 2000);
      const comment = text(data.comment ?? '', 2000);
      const now = Date.now();
      const responseId = crypto.randomUUID();
      let result;
      try {
        result = await env.DB.prepare(`INSERT INTO responses (id, round_id, name, name_key, email, browser_hash, answers, additional_quality, comment, submitted_at, invitation_hash)
          SELECT ?, id, ?, ?, ?, ?, ?, ?, ?, ?, ? FROM rounds
          WHERE id = ? AND closed_at IS NULL AND deadline > ? AND expires_at > ?
          AND NOT EXISTS (SELECT 1 FROM responses WHERE round_id = ? AND lower(email) = ? AND (? = 1 OR invitation_hash IS NOT NULL))
          AND (SELECT COUNT(*) FROM responses WHERE round_id = ?) < max_responses`).bind(responseId, name, personal ? '\u0001' + invitationHash : normalizeName(name), email, await hash(id + ':' + data.browserToken), JSON.stringify(answers), additionalQuality, comment, now, invitationHash, id, now, now, id, email, Number(sluzOnly), id).run();
      } catch (error) {
        if (/UNIQUE constraint failed: responses\.(?:round_id|name_key|browser_hash|invitation_hash)/.test(error.message)) fail(409, 'duplicate_response');
        throw error;
      }
      if (!result.meta.changes) {
        if (await env.DB.prepare('SELECT 1 FROM responses WHERE round_id = ? AND lower(email) = ? AND (? = 1 OR invitation_hash IS NOT NULL)').bind(id,email,Number(sluzOnly)).first()) fail(409,'duplicate_response');
        fail(410,'round_closed_or_full');
      }
      return json({responseId}, 201);
    }
    fail(405, 'method_not_allowed');
  }
  if (path.startsWith('api/teacher/')) {
    const owner = await teacher(request, env);
    if (path === 'api/teacher/me' && request.method === 'GET') return json({teacherId:owner});
    if(path==='api/teacher/mail/capabilities' && request.method==='GET')return json({mail:await mailStatus(env)});
    if(path==='api/teacher/mail/send' && request.method==='POST')return json(await sendMail(env,owner,await body(request,7500000)));
    const match = path.match(/^api\/teacher\/rounds\/([a-f0-9-]{36})(\/(?:responses|close|reopen|invitations))?$/);
    if (!match) fail(404, 'not_found');
    const id = match[1];
    if (!match[2] && request.method === 'PUT') {
      const data = await body(request);
      const title = text(data.title, 160, true);
      if (data.emailPolicy !== undefined && data.emailPolicy !== 'sluz') fail(400,'invalid_input');
      if (!Array.isArray(data.criteria) || data.criteria.length < 1 || data.criteria.length > 20) fail(400, 'invalid_criteria');
      const criteria = data.criteria.map(c => {
        if (!c || !/^[a-z0-9_]{1,64}$/.test(c.id) || !Array.isArray(c.scaleLabels) || c.scaleLabels.length !== 5) fail(400, 'invalid_criteria');
        return {id:c.id, label:text(c.label, 250, true), scaleLabels:c.scaleLabels.map(v=>text(v, 80, true))};
      });
      if (new Set(criteria.map(c=>c.id)).size !== criteria.length) fail(400, 'invalid_criteria');
      const now = Date.now();
      const existing = await env.DB.prepare('SELECT * FROM rounds WHERE id = ?').bind(id).first();
      const deadline = data.deadline ? Date.parse(data.deadline) : (existing?.deadline ?? now + 30 * DAY);
      const max = data.maxResponses;
      if (!Number.isInteger(max) || max < 1 || max > 200) fail(400, 'invalid_input');
      if (!Number.isFinite(deadline) || (!existing && (deadline <= now || deadline > now + 90 * DAY))) fail(400, 'invalid_deadline');
      const encoded = JSON.stringify(criteria);
      if (existing) {
        if (existing.teacher_id !== owner || existing.expires_at <= now) fail(404, 'round_not_found');
        if (existing.title !== title || existing.criteria !== encoded || existing.deadline !== deadline || existing.max_responses !== max) fail(409, 'round_conflict');
        return json({roundId:id});
      }
      const count = await env.DB.prepare('SELECT COUNT(*) AS n FROM rounds WHERE teacher_id = ? AND expires_at > ?').bind(owner, now).first();
      if (count.n >= 200) fail(429, 'round_limit');
      await env.DB.prepare('INSERT INTO rounds (id, teacher_id, title, criteria, deadline, expires_at, created_at, max_responses, sluz_only) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)').bind(id, owner, title, encoded, deadline, now + 90 * DAY, now, max, Number(data.emailPolicy === 'sluz')).run();
      return json({roundId:id}, 201);
    }
    const round = await ownedRound(env, id, owner);
    if (match[2] === '/invitations' && request.method === 'PUT') {
      if (!open(round)) fail(410, 'round_closed');
      const { hashes } = await body(request);
      if (!Array.isArray(hashes) || !hashes.length || hashes.length > round.max_responses ||
          new Set(hashes).size !== hashes.length || hashes.some(h => typeof h !== 'string' || !/^[a-f0-9]{64}$/.test(h))) fail(400,'invalid_invitations');
      // One transaction. Re-exporting the same roster must leave all links valid.
      const encoded = JSON.stringify(hashes);
      const [, check] = await env.DB.batch([
        env.DB.prepare(`INSERT OR IGNORE INTO invitations (token_hash,round_id)
          SELECT value, ? FROM json_each(?)
          WHERE (SELECT COUNT(*) FROM (SELECT token_hash FROM invitations WHERE round_id=? UNION SELECT value FROM json_each(?))) <= ?`)
          .bind(id,encoded,id,encoded,round.max_responses),
        env.DB.prepare('SELECT count(*) AS n FROM invitations WHERE round_id=? AND token_hash IN (SELECT value FROM json_each(?))').bind(id,encoded)
      ]);
      if (check.results[0].n !== hashes.length) fail(409,'invitation_conflict');
      return json({registered:hashes.length});
    }
    if (match[2] === '/responses' && request.method === 'GET') {
      const cursor = Number(url.searchParams.get('cursor') || 0);
      if (!Number.isSafeInteger(cursor) || cursor < 0) fail(400, 'invalid_cursor');
      const rows = await env.DB.prepare('SELECT * FROM responses WHERE round_id = ? AND seq > ? ORDER BY seq LIMIT 100').bind(id, cursor).all();
      return json({closed:!open(round), responses:rows.results.map(r=>({responseId:r.id, roundId:id, timestamp:new Date(r.submitted_at).toISOString(), name:r.name, email:r.email, ...(r.invitation_hash ? {invitationHash:r.invitation_hash} : {}), answers:JSON.parse(r.answers), additionalQuality:r.additional_quality, comment:r.comment})), nextCursor:rows.results.length === 100 ? rows.results.at(-1).seq : null});
    }
    if (match[2] === '/close' && request.method === 'POST') {
      const now = Date.now();
      await env.DB.prepare('UPDATE rounds SET closed_at = COALESCE(closed_at, ?), expires_at = MIN(expires_at, ?) WHERE id = ? AND teacher_id = ?').bind(now, (round.closed_at || now) + 30 * DAY, id, owner).run();
      return json({closed:true});
    }
    if (match[2] === '/reopen' && request.method === 'POST') {
      const data = await body(request), now = Date.now();
      const deadline = typeof data.deadline === 'string' ? Date.parse(data.deadline) : NaN;
      if (!Number.isFinite(deadline) || deadline <= now || deadline > now + 90 * DAY) fail(400, 'invalid_deadline');
      // Keep the round ID, answers and duplicate guards. Extend retention only
      // after this explicit teacher action, never as a side effect of polling.
      const result = await env.DB.prepare('UPDATE rounds SET closed_at = NULL, deadline = ?, expires_at = ? WHERE id = ? AND teacher_id = ? AND expires_at > ?').bind(deadline, now + 90 * DAY, id, owner, now).run();
      if (!result.meta.changes) fail(404, 'round_not_found');
      return json({closed:false,deadline:new Date(deadline).toISOString()});
    }
    if (!match[2] && request.method === 'DELETE') {
      await env.DB.prepare('DELETE FROM rounds WHERE id = ? AND teacher_id = ?').bind(id, owner).run();
      return json({deleted:true});
    }
    fail(405, 'method_not_allowed');
  }
  if (env.PORTFOLIO && url.hostname === 'timolu.ch' && !path.startsWith('api/') &&
      ['GET','HEAD'].includes(request.method) && request.headers.get('Accept')?.includes('text/html')) {
    try {
      const page = await env.PORTFOLIO.fetch('https://timolu.ch/404');
      if (page.headers.get('Content-Type')?.includes('text/html')) {
        return new Response(request.method === 'HEAD' ? null : page.body, {status:404, headers:page.headers});
      }
    } catch {}
  }
  return json({error:'not_found'}, 404);
}
export default {
  async fetch(request, env) {
    try { return await route(request, env); }
    catch (error) { return json({error:error.publicCode || 'internal_error',...(env.MAIL_SANDBOX==='true' && error.mailDiagnostic?{diagnostic:error.mailDiagnostic}:{})}, error.status || 500); }
  },
  async scheduled(controller, env) {
    await env.DB.prepare('DELETE FROM rounds WHERE expires_at <= ?').bind(Date.now()).run();
  }
};
