// Shared storage for the site. Everything lives in one private JSON blob.
// Requires env vars: SITE_PASSCODE, plus a connected Vercel Blob store (private).
import { get, put, BlobPreconditionFailedError } from '@vercel/blob';
import { timingSafeEqual } from 'node:crypto';

const PATH = 'our-places/data.json';
const EMPTY = { settings: {}, places: [], deleted: [] };

function passcodeOk(given) {
  const want = process.env.SITE_PASSCODE || '';
  const a = Buffer.from(String(given || ''));
  const b = Buffer.from(want);
  return want.length > 0 && a.length === b.length && timingSafeEqual(a, b);
}

async function readCurrent() {
  const r = await get(PATH, { access: 'private', useCache: false });
  if (!r || r.statusCode !== 200) return { data: structuredClone(EMPTY), etag: null };
  const text = await new Response(r.stream).text();
  return { data: { ...EMPTY, ...JSON.parse(text) }, etag: r.blob.etag };
}

// Merge two copies: newest edit of each place wins, deletions always win.
function merge(base, incoming) {
  const deleted = new Map();
  for (const d of [...(base.deleted || []), ...(incoming.deleted || [])]) {
    if (!deleted.has(d.id) || deleted.get(d.id).at < d.at) deleted.set(d.id, d);
  }
  const places = new Map();
  for (const p of [...(base.places || []), ...(incoming.places || [])]) {
    if (deleted.has(p.id)) continue;
    const cur = places.get(p.id);
    if (!cur || (p.updatedAt || 0) > (cur.updatedAt || 0)) places.set(p.id, p);
  }
  const bs = base.settings || {}, is = incoming.settings || {};
  return {
    settings: (is.updatedAt || 0) >= (bs.updatedAt || 0) ? is : bs,
    places: [...places.values()],
    deleted: [...deleted.values()].slice(-500),
  };
}

export default async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  if (!process.env.SITE_PASSCODE) return res.status(500).json({ error: 'SITE_PASSCODE is not set' });
  if (!passcodeOk(req.headers['x-passcode'])) return res.status(401).json({ error: 'Wrong passcode' });

  try {
    if (req.method === 'GET') {
      const { data } = await readCurrent();
      return res.status(200).json({ data });
    }
    if (req.method === 'PUT') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
      if (!body || !Array.isArray(body.places)) return res.status(400).json({ error: 'Bad data' });
      if (JSON.stringify(body).length > 2_000_000) return res.status(413).json({ error: 'Too large' });
      for (let attempt = 0; attempt < 4; attempt++) {
        const { data: current, etag } = await readCurrent();
        const merged = merge(current, body);
        try {
          await put(PATH, JSON.stringify(merged), {
            access: 'private',
            contentType: 'application/json',
            addRandomSuffix: false,
            ...(etag ? { ifMatch: etag } : { allowOverwrite: true }),
          });
          // One backup per day, just in case.
          const day = new Date().toISOString().slice(0, 10);
          put(`our-places/backups/${day}.json`, JSON.stringify(merged), {
            access: 'private', contentType: 'application/json', allowOverwrite: true,
          }).catch(() => {});
          return res.status(200).json({ data: merged });
        } catch (e) {
          if (e instanceof BlobPreconditionFailedError) continue; // someone else saved; re-merge
          throw e;
        }
      }
      return res.status(409).json({ error: 'Busy, try again' });
    }
    res.setHeader('Allow', 'GET, PUT');
    return res.status(405).json({ error: 'Method not allowed' });
  } catch (e) {
    console.error(e);
    return res.status(500).json({ error: 'Storage error' });
  }
}
