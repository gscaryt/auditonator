const Parse = (() => {
  const LIGHT = { '⬛': 'black', '🟥': 'red', '🟨': 'yellow', '🟩': 'green' };
  // position on the second triage axis: the dots a finding heading or a triage entry carries
  const DOTS = { '●●●': 'central', '●●○': 'supporting', '●○○': 'peripheral' };
  const POS_RE = /\s*(?:—\s*)?(●●●|●●○|●○○)(?:\s*(?:Central|Supporting|Peripheral))?\s*(?:—\s*)?/;
  const HEAD_RE = /^(?:\*\*|#{2,5}\s+)\s*(⬛|🟥|🟨|🟩)?\s*(●●●|●●○|●○○)?\s*(C?\d+)\.\s+(.+?)\s*(?:\*\*)?\s*$/u;
  // "Finding 3 — ●●● Central — statement": the position, and the text without it
  const takePos = s => { const m = s.match(POS_RE); return m ? { pos: DOTS[m[1]], text: s.replace(POS_RE, ' — ').replace(/^\s*—\s*|\s*—\s*$/g, '').trim() } : { pos: null, text: s }; };
  const heading = l => { const m = l.match(/^(#{1,6})\s+(.*)$/); return m && { level: m[1].length, text: m[2].trim() }; };
  const CONDITIONAL = /\s*(?:—\s*)?\*Conditional:?\*:?\s*(?:—\s*)?/;
  // the three group findings; audits before pipeline 1.3.0 list them unnumbered, as bulleted lists
  const LISTS = [['typo', /typo|grammat|spelling/i], ['misref', /misreferenc|cross-referenc/i], ['digit', /last digit|\bround(?:ing|ed)\b/i]];
  const listKind = s => (LISTS.find(([, re]) => re.test(s)) || [])[0] || null;
  // "- Evidence basis: Recomputed; Text against text — what they cover" under a triage entry
  const BASIS = /^\s*[-*]\s+(?:\*\*)?Evidence basis:(?:\*\*)?\s*(.*)$/i;
  const splitBasis = s => { const k = s.indexOf(' — '); return { values: (k < 0 ? s : s.slice(0, k)).split(/\s*;\s*/).map(v => v.trim()).filter(Boolean), covers: k < 0 ? '' : s.slice(k + 3).trim() }; };

  function splitTitle(raw) {
    let conditional = false;
    let s = raw.replace(/\*\*$/, '').trim();
    if (CONDITIONAL.test(s)) { conditional = true; s = s.replace(CONDITIONAL, ' — ').replace(/^\s*—\s*/, '').replace(/\s*—\s*—\s*/g, ' — ').trim(); }
    const k = s.lastIndexOf(' — ');
    return k > 0 ? { title: s.slice(0, k).trim(), location: s.slice(k + 3).trim(), conditional } : { title: s, location: '', conditional };
  }

  function section(lines, start) {
    const h = heading(lines[start]);
    let end = start + 1;
    while (end < lines.length) { const g = heading(lines[end]); if (g && g.level <= h.level) break; end++; }
    return lines.slice(start + 1, end);
  }

  // the audit's own numbers ("12.", sub-items "a.") when present, else the position
  function parseQueries(lines) {
    const tops = [];
    let last = null;
    for (const l of lines) {
      let m;
      if ((m = l.match(/^([*+-]|(\d+)[.)])\s+(.*)$/))) { tops.push(last = { num: m[2] || String(tops.length + 1), text: m[3].trim(), subs: [] }); }
      else if ((m = l.match(/^\s+([*+-]|\d+[.)])\s+(.*)$/)) && tops.length) { tops[tops.length - 1].subs.push(last = { text: m[2].trim() }); }
      else if (l.trim() && last && !heading(l) && !/^\s*---/.test(l)) last.text += ' ' + l.trim();
    }
    const queries = [], groups = {};
    tops.forEach((t, i) => {
      if (!t.subs.length) return queries.push({ id: `q${queries.length + 1}`, num: t.num, text: t.text, orig: t.text });
      const gid = `g${i + 1}`;
      groups[gid] = { num: t.num, header: t.text, kind: listKind(t.text) || 'list' };
      t.subs.forEach((s, k) => {
        const m = s.text.match(/^([a-z])[.)]\s+(.*)$/);
        const text = m ? m[2] : s.text;
        queries.push({ id: `q${queries.length + 1}`, num: t.num + (m ? m[1] : String.fromCharCode(97 + k)), text, orig: text, group: gid });
      });
    });
    return { queries, groups };
  }

  // "- Related entities: …", "- Finding type: …", "- Queries: …" at the top of a finding's body
  // ("Issue type" before pipeline 1.3.0)
  const META = /^\s*[-*]\s+(?:\*\*|\*)?(Related entities|Finding type|Issue type|Queries)(?::\*\*|:\*|\*\*:|\*:|:)\s*(.*)$/i;
  function splitMeta(body) {
    const meta = {};
    let i = 0;
    while (i < body.length && (!body[i].trim() || META.test(body[i]))) {
      const m = body[i].match(META);
      if (m) meta[/type$/i.test(m[1]) ? 't' : m[1].toLowerCase()[0]] = m[2].trim();
      i++;
    }
    if (!Object.keys(meta).length) return { body };
    return {
      body: body.slice(i),
      meta: {
        ents: meta.r || '',
        types: (meta.t || '').split(/\s*[;,]\s*/).filter(Boolean),
        queries: (meta.q || '').split(/\s*[;,]\s*|\s+and\s+/).map(s => s.replace(/^(?:Q|queries?)\s*/i, '').trim()).filter(Boolean).flatMap(span)
      }
    };
  }

  // "10a–10q" -> 10a … 10q, "20–22" -> 20, 21, 22
  function span(s) {
    const m = s.match(/^(\d+)([a-z])?\s*(?:[–—-]|to)\s*(\d+)?([a-z])?$/);
    if (!m) return [s];
    const [, a, x, b, y] = m, out = [];
    if (x && y && (!b || b === a) && y >= x) for (let c = x.charCodeAt(0); c <= y.charCodeAt(0); c++) out.push(a + String.fromCharCode(c));
    else if (!x && !y && b && +b > +a && b - a < 100) for (let n = +a; n <= +b; n++) out.push(String(n));
    return out.length ? out : [s];
  }

  function parseAudit(text) {
    const lines = text.split(/\r?\n/);
    const titleLine = lines.find(l => /^#\s/.test(l)) || '';
    const out = {
      msid: (titleLine.match(/—\s*(\S+)/) || [])[1] || '',
      manuscript: (lines.find(l => /^\*\*Manuscript:?\*\*/.test(l)) || '').replace(/^\*\*Manuscript:?\*\*:?\s*/, ''),
      findings: [], checked: '', notChecked: '', warning: '', read: '', run: {}, lists: {}, queries: [], groups: {}
    };
    const qIdx = lines.findIndex(l => { const h = heading(l); return h && /author quer/i.test(h.text); });
    const cIdx = lines.findIndex(l => { const h = heading(l); return h && /checked but not raised/i.test(h.text); });
    const stop = Math.min(...[qIdx, cIdx, lines.length].filter(i => i >= 0));
    const lit = lines.slice(0, stop).some(l => { const m = l.match(HEAD_RE); return m && m[1]; });
    const first = lines.findIndex(l => /^#{2,}\s/.test(l));
    const nc = lines.slice(0, first < 0 ? stop : first).find(l => /^\**Not checked\b/i.test(l));
    if (nc) out.notChecked = nc.replace(/^\**Not checked:?\**:?\s*/i, '').trim();
    // the conductor's lines: what to know before relying on the audit, and how much of the package was read
    lines.slice(0, first < 0 ? stop : first).forEach(l => { const h = l.match(/^\**(Warning|Read):\**\s*(.+?)\s*$/); if (h) out[h[1].toLowerCase()] = h[2]; });
    // the header lines of the run: Model, Pipeline version, Run, Compactions
    lines.slice(0, first < 0 ? stop : first).forEach(l => { const h = l.match(/^\**(Model|Pipeline version|Run|Compactions):\**\s*(.+?)\s*$/); if (h) out.run[h[1].toLowerCase().split(' ')[0]] = h[2]; });
    let sec = '', cur = null, lst = null;
    const closeList = () => {
      const body = lst ? lst.body.join('\n').trim() : '';
      if (body) out.lists[lst.kind] = out.lists[lst.kind] ? { title: out.lists[lst.kind].title, body: out.lists[lst.kind].body + '\n\n' + body } : { title: lst.title, body };
      lst = null;
    };
    const close = () => {
      if (!cur) return;
      const s = splitMeta(cur.body);
      cur.body = s.body.join('\n').trim();
      if (s.meta) cur.meta = s.meta;
      out.findings.push(cur); cur = null;
    };
    for (let i = 0; i < stop; i++) {
      const l = lines[i];
      const m = l.match(HEAD_RE);
      if (m && (m[1] || !lit)) {
        close(); lst = null;
        const t = splitTitle(m[4]);
        cur = { id: m[3], colour: LIGHT[m[1]] || null, pos: DOTS[m[2]] || null, section: sec, ...t, body: [] };
        continue;
      }
      const h = heading(l);
      if (h) {
        close(); closeList();
        if (h.level > 1 && !/part\s*\d|findings report|^findings$/i.test(h.text)) sec = h.text.replace(/^(?:[A-Z]|\d+)\.\s+/, '');
        if (listKind(h.text)) lst = { kind: listKind(h.text), title: sec, body: [] };
        continue;
      }
      if (/^\s*---+\s*$/.test(l)) { close(); continue; }
      if (cur) cur.body.push(l);
      else if (lst) lst.body.push(l);
    }
    close(); closeList();
    if (cIdx >= 0) out.checked = section(lines, cIdx).join('\n').trim();
    if (qIdx >= 0) Object.assign(out, parseQueries(section(lines, qIdx)));
    return out;
  }

  function parseCritical(text) {
    const lines = text.split(/\r?\n/);
    const out = {
      msid: ((lines.find(l => /^#\s/.test(l)) || '').match(/—\s*(\S+)/) || [])[1] || '',
      title: (lines.find(l => /^\*[^*].*\*\s*$/.test(l)) || '').replace(/^\*|\*\s*$/g, ''),
      claim: '', pattern: '', entries: [], typo: null, lists: {}
    };
    let colour = null, block = null, inSummary = false, pending = [], para = false, last = null;
    const pattern = [];
    for (const l of lines) {
      const h = heading(l);
      if (h && h.level <= 2) {
        const m = h.text.match(/^(⬛|🟥|🟨|🟩)/u);
        colour = m ? LIGHT[m[1]] : null;
        block = /^central claim/i.test(h.text) ? 'claim' : null;
        inSummary = /^summary/i.test(h.text);
        pending = []; para = false;
        continue;
      }
      if (block === 'claim') { out.claim += l + '\n'; continue; }
      if (inSummary) { if (!/^\s*\|/.test(l)) pattern.push(l); continue; }
      if (!colour) continue;
      if (!l.trim()) { if (para) { pending = []; para = false; } continue; }
      const bullet = /^\s*[-*]\s+(?!\*\*\*)/.test(l) && !/^\*\*/.test(l);
      const s = bullet ? l.replace(/^\s*[-*]\s+/, '') : l.trim();
      const bm = s.match(/^\*\*(Findings?\s+.+?\*?)\*\*(?!\*)\s*(.*)$/);
      if (bm) {
        if (para) { pending = []; para = false; }
        const inner = bm[1];
        const k = inner.indexOf(' — ');
        let head = k > 0 ? inner.slice(k + 3) : '';
        let brief = bm[2].replace(/^—\s*/, '');
        const ph = takePos(head), pb = takePos(brief);
        head = ph.text; brief = pb.text;
        const conditional = CONDITIONAL.test(head) || CONDITIONAL.test(brief);
        head = head.replace(CONDITIONAL, ' ').replace(/^\s*—\s*/, '').trim();
        brief = brief.replace(CONDITIONAL, ' ').replace(/^\s*—\s*/, '').trim();
        const e = { colour, pos: ph.pos || pb.pos, ids: (k > 0 ? inner.slice(0, k) : inner).replace(/^Findings?\s+/, '').match(/C?\d+/g) || [], head, brief, conditional };
        out.entries.push(last = e);
        if (!brief) pending.push(e);
        continue;
      }
      const eb = l.match(BASIS);
      if (eb) { if (last) last.basis = splitBasis(eb[1]); continue; }
      const lk = bullet && (listKind(s.split(' — ')[0].slice(0, 60)) || (/typograph/i.test(s) ? 'typo' : null));
      if (lk) {
        const lp = takePos(s.replace(/\*\*/g, '').trim());
        out.lists[lk] = { colour, pos: lp.pos, text: lp.text };
        if (lk === 'typo') out.typo = out.lists[lk];
        continue;
      }
      if (bullet || /^\s*\|/.test(l)) continue;
      pending.forEach(e => e.brief += (e.brief ? ' ' : '') + l.trim());
      para = true;
    }
    out.claim = out.claim.trim();
    out.pattern = pattern.join('\n').trim();
    return out;
  }

  const STOP = new Set(('the and for with from that this are was were not but its their which have has been than then into also each other these those there where when what does please check verify confirm double appear appears appear seem consistent agree given stated state reported against between both same can you whether used shown data given value values one two all any per only such under over more most less including particular attention respective corresponding').split(' '));

  function norm(s) {
    return s.toLowerCase()
      .replace(/<[^>]+>/g, ' ')
      .replace(/supplementary\s+(?:information\s+)?fig(?:ure)?s?\.?/g, ' sfig ')
      .replace(/extended\s+data\s+fig(?:ure)?s?\.?|\bed\s+fig(?:ure)?s?\.?/g, ' edfig ')
      .replace(/\bfig(?:ure)?s?\.?/g, ' fig ')
      .replace(/supplementary\s+tables?/g, ' stable ')
      .replace(/supplementary\s+data/g, ' sdata ')
      .replace(/supplementary\s+notes?/g, ' snote ');
  }

  function tokens(s, mult = 1, into = new Map()) {
    const t = norm(s);
    const add = (k, w) => into.set(k, Math.max(into.get(k) || 0, w * mult));
    for (const m of t.matchAll(/\b(sfig|edfig|fig|stable|table|sdata|snote)\s*(s?\d+)([a-z])?(?![a-z0-9])/g)) {
      add(m[1] + m[2], 3);
      if (m[3]) add(m[1] + m[2] + m[3], 3);
    }
    for (const w of t.match(/\d+(?:\.\d+)?|[\p{L}\p{N}]{3,}/gu) || []) {
      if (/^\d/.test(w)) { if (w.includes('.') || w.length >= 3) add(w, 2); }
      else if (!STOP.has(w)) add(w, 1);
    }
    return into;
  }

  // the audit's "Queries:" lines link first (first finding to claim a query keeps it; "19" claims all of group 19);
  // whatever stays unlinked, and every query of an audit without those lines, is matched by wording;
  // the queries of a class the audit lists without a number go to that class's own finding (T, M, R)
  const OWN = { misref: 'M', digit: 'R' };
  function link(findings, queries, groups) {
    findings.forEach(f => (f.meta ? f.meta.queries : []).forEach(n => {
      const g = Object.keys(groups).find(k => groups[k].num === n);
      queries.forEach(q => { if (!q.finding && (q.num === n || (g && q.group === g))) { q.finding = f.id; q.linked = true; } });
    }));
  }

  function match(findings, queries, groups, lists = {}) {
    if (!findings.length) return;
    link(findings, queries, groups);
    queries = queries.filter(q => !q.finding);
    if (!queries.length) return;
    const docs = findings.map(f => tokens(f.body, 1, tokens(f.title + ' ' + f.location, 2)));
    const df = new Map();
    docs.forEach(d => d.forEach((_, k) => df.set(k, (df.get(k) || 0) + 1)));
    const N = docs.length;
    const idf = k => Math.log((N + 1) / ((df.get(k) || 0) + 0.5));
    const score = q => {
      const qt = tokens(q.text);
      let tot = 0; qt.forEach((w, k) => tot += w * idf(k));
      return docs.map(d => { let s = 0; qt.forEach((w, k) => { if (d.has(k)) s += w * idf(k) * Math.min(1, d.get(k) / 2); }); return tot ? s / tot : 0; });
    };
    const main = queries.filter(q => !q.group);
    const LAMBDA = 0.12;
    if (main.length) {
      const S = main.map(score), n = N;
      const best = S.map(() => new Array(n).fill(-Infinity)), from = S.map(() => new Array(n).fill(-1));
      for (let j = 0; j < n; j++) best[0][j] = S[0][j] - LAMBDA * j;
      for (let i = 1; i < main.length; i++)
        for (let j = 0; j < n; j++)
          for (let k = 0; k <= j; k++) {
            const v = best[i - 1][k] - LAMBDA * Math.max(0, j - k - 1) + S[i][j];
            if (v > best[i][j]) { best[i][j] = v; from[i][j] = k; }
          }
      let j = 0, bv = -Infinity;
      for (let k = 0; k < n; k++) { const v = best[main.length - 1][k] - LAMBDA * (n - 1 - k); if (v > bv) { bv = v; j = k; } }
      for (let i = main.length - 1; i >= 0; i--) { main[i].finding = findings[j].id; j = from[i][j]; }
    }
    const typoF = findings.find(f => /typo|grammat/i.test(f.title));
    Object.entries(groups).forEach(([gid, g]) => {
      const items = queries.filter(q => q.group === gid);
      if (g.kind === 'typo') return items.forEach(q => q.finding = typoF ? typoF.id : 'T');
      if (OWN[g.kind] && lists[g.kind]) return items.forEach(q => q.finding = OWN[g.kind]);
      const S = items.map(score), sum = new Array(N).fill(0);
      S.forEach(r => r.forEach((v, j) => sum[j] += v));
      const G = sum.indexOf(Math.max(...sum));
      items.forEach((q, i) => {
        const b = S[i].indexOf(Math.max(...S[i]));
        q.finding = findings[S[i][b] > S[i][G] + 0.15 ? b : G].id;
      });
    });
  }

  // the findings data (<MSID>-Findings_<TAG>.json) as the two parsers would give them from the audit and triage files
  function fromData(d) {
    const findings = d.findings.map(f => ({
      id: f.number, colour: f.colour, pos: f.position, section: f.section || '', title: f.title, location: f.location || '',
      conditional: !!f.conditional, body: f.body || '',
      meta: { ents: (f.related_entities || []).join('; '), types: f.finding_type || [], queries: f.queries || [] }
    }));
    const queries = [], groups = {};
    let g = 0;
    d.queries.forEach(q => {
      if (q.lead) { groups[`g${++g}`] = { num: q.number, header: q.text, kind: listKind(q.text) || 'list' }; return; }
      const gid = q.group && Object.keys(groups).find(k => groups[k].num === q.group);
      queries.push({ id: `q${queries.length + 1}`, num: q.number, text: q.text, orig: q.text, ...(gid ? { group: gid } : {}) });
    });
    const run = {};
    [['model', d.model], ['pipeline', d.pipeline], ['run', d.run], ['compactions', d.compactions]].forEach(([k, v]) => { if (v) run[k] = v; });
    const A = {
      msid: d.msid || '', manuscript: d.manuscript || '', findings, run, lists: {}, queries, groups,
      checked: (d.checked_but_not_raised || []).map(s => `- ${s}`).join('\n'), notChecked: d.not_checked || '',
      warning: d.warning || '', read: d.read || ''
    };
    const byId = new Map(d.findings.map(f => [f.number, f]));
    const C = {
      msid: d.msid || '', title: d.title || '', claim: d.central_claim || '', pattern: d.recurrence || '', typo: null, lists: {},
      entries: (d.triage_order || d.findings.map(f => f.number)).map(id => byId.get(id)).filter(Boolean).map(f => ({
        colour: f.colour, pos: f.position, ids: [f.number], head: f.statement || '', brief: f.reason || '', conditional: !!f.conditional,
        basis: f.evidence_basis && f.evidence_basis.values && f.evidence_basis.values.length ? f.evidence_basis : undefined
      }))
    };
    return { A, C };
  }

  return { parseAudit, parseCritical, match, fromData };
})();

if (typeof module !== 'undefined') module.exports = Parse;
