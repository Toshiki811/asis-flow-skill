'use strict';
/* 画面。サーバー（server.py）が直した出来事を受け取り、いまの状態を描く。文字は必ず textContent で入れる（資料の中の文が、画面の部品として動かないように） */

const $ = s => document.querySelector(s);
const main = $('#main'), bar = $('#bar');
let leave = () => {};                                   // いまの画面を離れるときの後始末

function h(tag, props = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (v === false || v == null) continue;
    if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'class') el.className = v;
    else if (k in el && typeof v !== 'string') el[k] = v;
    else el.setAttribute(k, v);
  }
  return fill(el, ...kids);
}
/* 中身を入れ替える。false や null は出さない（条件で出し分けるため） */
function fill(el, ...kids) { el.replaceChildren(...kids.flat(9).filter(x => x != null && x !== false)); return el; }
const usd = n => '$' + n.toFixed(2);
let toastTimer;
function toast(text) { $('#toast').textContent = text; clearTimeout(toastTimer); toastTimer = setTimeout(() => { $('#toast').textContent = ''; }, 7000); }

async function api(path, opts = {}) {
  const body = opts.json ? JSON.stringify(opts.json) : opts.body;
  const res = await fetch('/api' + path, { method: opts.method || (body ? 'POST' : 'GET'), body, headers: { 'X-App': 'asis-flow', ...(opts.json ? { 'Content-Type': 'application/json' } : {}) } });
  const data = await res.json().catch(() => ({}));
  if (res.status === 401 && path !== '/login') { door(); throw new Error(''); }
  if (!res.ok) throw new Error(data.error || data.detail?.[0]?.msg || `うまくいきませんでした（${res.status}）`);
  return data;
}
/* ボタンを押している間は押せなくし、失敗は下に出す */
const act = fn => async e => {
  e.preventDefault?.();
  const b = e.submitter || e.currentTarget;
  b.disabled = true;
  try { await fn(e); } catch (err) { if (err.message) toast(err.message); } finally { b.disabled = false; }
};

/* ---------------- 合言葉 */
function door() {
  leave(); leave = () => {};
  bar.replaceChildren();
  const pw = h('input', { type: 'password', autocomplete: 'current-password', required: true, 'aria-label': '合言葉' });
  main.replaceChildren(h('form', { class: 'sheet door stack', onsubmit: act(async () => { await api('/login', { json: { password: pw.value } }); route(); }) },
    h('h1', {}, '合言葉を入れてください'), pw, h('button', { class: 'btn main' }, '入る')));
  pw.focus();
}

/* ---------------- はじめの画面 */
const STATUS = { running: '動いています', rescheduling: '動いています', idle: 'あなたを待っています', closed: '閉じました' };

async function home() {
  document.title = '業務フロー起こし';
  const { jobs, total, free } = await api('/jobs');
  bar.replaceChildren(h('span', { class: 'num' }, `使える残り ${usd(free)} ／ 全体の上限 ${usd(total)}`));
  let files = [];
  const list = h('ul', { class: 'picked small' });
  const show = () => list.replaceChildren(...files.map(f => h('li', {}, f.name)));
  const pick = h('input', { type: 'file', multiple: true, onchange: () => { files = [...pick.files]; show(); } });
  const drop = h('label', { class: 'drop',
    ondragover: e => { e.preventDefault(); drop.classList.add('over'); },
    ondragleave: () => drop.classList.remove('over'),
    ondrop: e => { e.preventDefault(); drop.classList.remove('over'); files = [...e.dataTransfer.files]; show(); } },
    pick, h('strong', {}, '資料をここに置く'), h('br'), h('span', { class: 'soft small' }, '押して選ぶこともできます。PowerPoint・PDF・Excel・Word・画像。合わせて 30MB まで'));
  const note = h('textarea', { maxlength: 2000, placeholder: '例: 対象は経理部の業務だけ。改訂前の規程は見なくてよい' });
  const budget = h('input', { type: 'number', min: '0.5', step: '0.1', max: String(free), value: Math.min(4, free).toFixed(2), required: true });
  const begin = sample => act(async () => {
    const form = new FormData();
    if (sample) form.append('sample', 'true'); else files.forEach(f => form.append('files', f, f.name));
    form.append('note', note.value); form.append('budget', budget.value);
    const s = await api('/jobs', { body: form });
    location.hash = '#/job/' + s.id;
  });
  main.replaceChildren(
    h('h1', {}, 'マニュアルから、いまの業務フローを起こす'),
    h('p', { class: 'lead' }, '資料を渡すと、ページを1枚ずつ読んで、現状の業務フロー図と一覧表を、Excel で作ります。途中で2回、読み方が合っているかを確かめます。'),
    h('div', { class: 'home' },
      h('form', { class: 'sheet stack', onsubmit: begin(false) },
        drop, list,
        h('label', { class: 'field' }, h('span', {}, '伝えておくこと（なくてもよい）'), note),
        h('label', { class: 'field' }, h('span', {}, 'この仕事の費用の上限（米ドル）'), budget, h('span', { class: 'soft small', style: 'font-weight:400' }, '上限に達すると止まります。あとから上げて続けられます')),
        h('div', { class: 'row' }, h('button', { class: 'btn main' }, 'フローを起こす'), h('button', { class: 'btn', type: 'button', onclick: begin(true) }, '架空の資料で試す')),
        h('p', { class: 'soft small' }, '渡した資料は Anthropic のクラウドに置かれ、仕事を消すまで残ります。')),
      h('section', { class: 'sheet' }, h('h2', {}, 'これまでの仕事'),
        jobs.length ? h('ul', { class: 'jobs' }, jobs.map(s => h('li', {}, h('a', { href: '#/job/' + s.id },
          h('strong', {}, s.title), h('span', { class: 'num' }, usd(s.cost)),
          h('span', { class: 'soft small' }, new Date(s.created).toLocaleString('ja-JP', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' })), h('span', { class: 'soft small' }, STATUS[s.status] || s.status)))))
          : h('p', { class: 'soft' }, 'まだありません。左の「架空の資料で試す」から始められます。'))));
}

/* ---------------- 進み具合の図（レーン2本の業務フロー。横長なら左から右、狭ければ上から下） */
const NODES = [
  { id: 's', at: 0, you: 1, text: '資料を渡す', pill: 1 }, { id: 1, at: 0, text: '資料を数える' }, { id: 2, at: 1, text: '画像にする' }, { id: 3, at: 2, text: '階層を読む' },
  { id: 'c1', at: 2, you: 1, text: '階層を確かめる' }, { id: 4, at: 3, text: 'ページを読む' }, { id: 5, at: 4, text: '用語と分類' },
  { id: 'c2', at: 4, you: 1, text: '分類を確かめる' }, { id: 6, at: 5, text: 'フローにする' }, { id: 7, at: 6, text: '図に書き出す' }, { id: 8, at: 7, text: '原典と照合' }, { id: 9, at: 8, text: '報告書' },
  { id: 'e', at: 8, you: 1, text: '受け取る', pill: 1 }];

function flow(states, wide) {
  const NS = 'http://www.w3.org/2000/svg';
  const g = (tag, props, ...kids) => { const el = document.createElementNS(NS, tag); for (const k in props) el.setAttribute(k, props[k]); el.append(...kids); return el; };
  const W = 102, H = 42, step = wide ? 120 : 64, head = 32, lane = wide ? 78 : 164, all = NODES.length;
  // along＝流れの向き、across＝レーンの向き。狭いときは、この2つを入れ替えるだけ
  const len = head + 9 * step + (wide ? 4 : 10), span = lane * 2;
  const P = n => { const a = head + step * (n.at + .5) + (wide ? 2 : 4), b = lane * (n.you ? 1.5 : .5); return wide ? [a, b] : [b, a]; };
  const svg = g('svg', { viewBox: wide ? `0 0 ${len} ${span}` : `0 0 ${span} ${len}`, role: 'img', 'aria-label': '進み具合: ' + (NODES.find(n => ['now', 'turn'].includes(states[n.id]))?.text || '') });
  ['エージェント', 'あなた'].forEach((name, i) => {
    const [x, y, w, hh] = wide ? [0, lane * i, head, lane] : [lane * i, 0, lane, head];
    svg.append(g('rect', { class: 'lane', x: wide ? 0 : lane * i, y: wide ? lane * i : 0, width: wide ? len : lane, height: wide ? lane : len }),
      g('rect', { class: 'head' + (i ? ' you' : ''), x, y, width: w, height: hh }));
    const t = g('text', { x: x + w / 2, y: y + hh / 2, 'text-anchor': 'middle', 'dominant-baseline': 'central', 'font-size': 11, 'font-weight': 700, ...(wide ? { transform: `rotate(-90 ${x + w / 2} ${y + hh / 2})` } : {}) });
    t.textContent = name; svg.append(t);
  });
  for (let i = 0; i < all - 1; i++) {
    const a = NODES[i], b = NODES[i + 1], [ax, ay] = P(a), [bx, by] = P(b), done = states[b.id] !== 'todo' ? ' done' : '';
    const dx = Math.sign(bx - ax), dy = Math.sign(by - ay);
    let d, tip;                                         // 線は、流れの向きに出て、直角に1回だけ曲がる
    if (ax === bx || ay === by) { d = `M${ax + dx * W / 2} ${ay + dy * H / 2}L${bx - dx * (W / 2 + 6)} ${by - dy * (H / 2 + 6)}`; tip = [bx - dx * W / 2, by - dy * H / 2, dx, dy]; }
    else if (wide) { d = `M${ax + W / 2} ${ay}H${bx}V${by + H / 2 + 6}`; tip = [bx, by + H / 2, 0, -1]; }
    else { d = `M${ax} ${ay + H / 2}V${by}H${bx + W / 2 + 6}`; tip = [bx + W / 2, by, -1, 0]; }
    const [tx, ty, ux, uy] = tip;
    svg.append(g('path', { class: 'edge' + done, d }), g('path', { class: 'tip' + done, d: `M${tx} ${ty}l${-7 * ux - 4 * uy} ${-7 * uy - 4 * ux}l${8 * uy} ${8 * ux}z` }));
  }
  for (const n of NODES) {
    const [x, y] = P(n), st = states[n.id], box = { x: x - W / 2, y: y - H / 2, width: W, height: H, rx: n.pill ? H / 2 : 0 };
    const t = g('text', { x, y, 'text-anchor': 'middle', 'dominant-baseline': 'central', 'font-size': 12.5 }); t.textContent = n.text;
    svg.append(g('g', { class: st + (states.live && st === 'now' ? ' live' : '') }, ...(st === 'now' ? [g('rect', { class: 'halo', ...box, style: `transform-origin:${x}px ${y}px` })] : []), g('rect', { class: 'box', ...box }), t));
  }
  return svg;
}

/* ---------------- エージェントの文（見出し・箇条書き・表・太字だけの Markdown） */
function prose(text) {
  const inline = s => s.split(/(\*\*[^*]+\*\*|`[^`]+`)/).filter(Boolean).map(p => p.startsWith('**') && p.length > 4 ? h('strong', {}, p.slice(2, -2)) : p.startsWith('`') && p.length > 2 ? h('code', {}, p.slice(1, -1)) : p);
  const out = h('div', { class: 'said' }), lines = text.split('\n');
  const take = (rx, i) => { let j = i; while (j < lines.length && rx.test(lines[j])) j++; return j; };
  for (let i = 0; i < lines.length;) {
    const l = lines[i];
    if (!l.trim()) { i++; continue; }
    if (/^\s*\|/.test(l)) {
      const j = take(/^\s*\|/, i), cells = lines.slice(i, j).filter(r => !/^[\s|:-]+$/.test(r)).map(r => r.trim().replace(/^\||\|$/g, '').split('|').map(c => c.trim()));
      out.append(h('div', { class: 'tbl' }, h('table', {}, cells.map((r, k) => h('tr', {}, r.map(c => h(k ? 'td' : 'th', {}, inline(c)))))))); i = j;
    } else if (/^\s*([-*]|\d+[.)])\s/.test(l)) {
      const j = take(/^\s*([-*]|\d+[.)])\s/, i);
      out.append(h(/^\s*\d/.test(l) ? 'ol' : 'ul', {}, lines.slice(i, j).map(r => h('li', {}, inline(r.replace(/^\s*([-*]|\d+[.)])\s+/, '')))))); i = j;
    } else if (/^#{1,6}\s/.test(l)) { out.append(h('h3', {}, inline(l.replace(/^#+\s*/, '')))); i++; }
    else { const j = Math.max(i + 1, take(/^(?!\s*(\||[-*]\s|\d+[.)]\s|#))\s*\S/, i)); out.append(h('p', {}, lines.slice(i, j).flatMap((r, k) => k ? [h('br'), ...inline(r)] : inline(r)))); i = j; }
  }
  return out;
}

/* ---------------- 仕事の画面 */
async function job(id) {
  let info = await api('/jobs/' + id);
  const S = { state: info.status === 'closed' ? 'terminated' : 'running', step: 0, seen: new Set(), log: [], asks: new Map(), done: new Set(), last: '', now: '資料を受け取りました', files: [], tab: 0, ready: false };
  const ids = new Set();
  const flowBox = h('div', { class: 'sheet flow' }), turnBox = h('div'), resultBox = h('div'), logBox = h('ul', { class: 'log' });
  const side = h('section', { class: 'sheet' }, h('h2', {}, 'したこと'), logBox);
  main.replaceChildren(h('h1', { style: 'margin-bottom:14px' }, info.title), flowBox, h('div', { class: 'desk' }, h('div', { class: 'stack' }, turnBox, resultBox), side));

  const refresh = async () => { info = await api('/jobs/' + id); drawBar(); };
  let costTimer; const costSoon = () => { clearTimeout(costTimer); costTimer = setTimeout(() => refresh().catch(() => {}), 1200); };
  const loadFiles = async () => { S.files = await api(`/jobs/${id}/files`); drawResult(); drawFlow(); };
  const send = (path, json) => api(`/jobs/${id}/${path}`, { method: 'POST', json: json || {} });
  const pending = () => [...S.asks.values()].filter(a => !S.done.has(a.ask));
  const finished = () => ['end_turn', 'terminated'].includes(S.state) && S.seen.has(9) && S.files.length > 0;

  const gauge = h('b'), money = h('span');
  let barKey;
  function drawBar() {
    const running = S.state === 'running', shut = info.status === 'closed';
    gauge.style.width = Math.min(100, info.cost / (info.cap || 1) * 100) + '%';
    money.textContent = `${usd(info.cost)} ／ 上限 ${usd(info.cap)}`;
    if (barKey === running + '/' + shut) return;        // ボタンは、変わったときだけ作り直す（押している最中に入れ替わると、押したことにならない）
    barKey = running + '/' + shut;
    fill(bar,
      h('span', { class: 'meter num' }, h('i', { 'aria-hidden': 'true' }, gauge), money),
      running && h('button', { class: 'btn low', onclick: act(async () => { await send('stop'); toast('区切りのよい所で止まります'); }) }, '止める'),
      !running && !shut && h('button', { class: 'btn low', onclick: act(async () => { if (confirm('この仕事を閉じますか？ 続きはできなくなります。履歴と成果物は残り、使わなかった上限が空きます。')) { await send('close'); route(); } }) }, '閉じる'),
      !running && h('button', { class: 'btn low', onclick: act(async () => { if (confirm('この仕事を消しますか？ 資料・履歴・成果物が消えて、元に戻せません。')) { await api('/jobs/' + id, { method: 'DELETE' }); location.hash = '#/'; } }) }, '消す'));
  }

  const wideNow = () => flowBox.clientWidth >= 820;
  let wide;
  function drawFlow() {
    wide = wideNow();
    const st = { live: S.state === 'running' }, ask = pending().find(a => a.input), end = finished();
    const turn = ask ? 'c' + ask.input.checkpoint : end ? 'e' : null;
    const passed = n => end || (n.id === 's') || (typeof n.id === 'number' ? S.seen.has(n.id) : S.done.has([...S.asks.values()].find(a => a.input && 'c' + a.input.checkpoint === n.id)?.ask));
    for (const n of NODES) st[n.id] = n.id === turn ? 'turn' : passed(n) ? 'done' : 'todo';
    if (end && S.state === 'terminated') st.e = 'done'; else if (!turn && S.step) st[S.step] = 'now';
    flowBox.replaceChildren(flow(st, wide));
  }

  function form(a) {
    const q = a.input, picks = [];
    const rows = q.rows || [], free = h('textarea', { 'aria-label': 'ほかに伝えること', placeholder: '違う所や、補いたいことがあれば' });
    return h('form', { class: 'sheet turn-card', onsubmit: act(async () => {
      await send('answer', { ask: a.ask, answers: picks.map(p => p()), message: free.value });
      S.done.add(a.ask); S.now = '答えを受け取りました'; S.state = 'running'; draw();
    }) },
      h('header', {}, h('h2', {}, '確かめてください: ' + q.title)),
      h('div', { class: 'stack' }, prose(q.summary || ''),
        rows.length > 0 && h('div', { class: 'tbl' }, h('table', {}, h('tr', {}, ['大分類', '業務（図1枚）', '原典'].map(t => h('th', {}, t))), rows.map(r => h('tr', {}, h('td', {}, r.group), h('td', {}, h('strong', {}, r.name)), h('td', { class: 'small' }, r.source))))),
        (q.questions || []).map((x, i) => {
          const name = `q${i}`, other = h('input', { type: 'text', 'aria-label': 'ほかの答え', placeholder: 'ほかの答え', oninput: () => { otherPick.checked = true; } });
          const otherPick = h('input', { type: 'radio', name });
          const opts = [...new Set([x.default, ...(x.options || [])].filter(Boolean))].map(o => [o, h('input', { type: 'radio', name, checked: o === x.default })]);
          picks.push(() => ({ id: x.id, answer: otherPick.checked ? other.value : opts.find(([, r]) => r.checked)?.[0] || '' }));
          return h('fieldset', {}, h('legend', {}, x.question),
            opts.map(([o, r]) => h('label', { class: 'opt' }, r, h('span', {}, o, o === x.default && h('span', { class: 'tag' }, '仮の答え')))), h('div', { class: 'opt' }, otherPick, other));
        }),
        h('label', { class: 'field' }, h('span', {}, 'ほかに伝えること（なくてもよい）'), free),
        h('div', { class: 'row' }, h('button', { class: 'btn main' }, 'この内容で進める'))));
  }

  const replyBox = label => {
    const t = h('textarea', { 'aria-label': label, required: true });
    return h('form', { class: 'stack', onsubmit: act(async () => { await send('message', { text: t.value }); S.state = 'running'; S.now = '伝言を受け取りました'; draw(); }) }, h('label', { class: 'field' }, h('span', {}, label), t), h('button', { class: 'btn' }, '送って続ける'));
  };

  let turnKey;
  function drawTurn() {
    const wait = pending();
    const key = JSON.stringify([wait.map(a => a.ask), S.state, wait.length || S.state !== 'running' ? '' : S.now, S.last, finished(), info.cap]);
    if (key === turnKey) return;                        // 変わっていなければ、作り直さない（入力の途中の文を消さない）
    turnKey = key;
    document.title = (wait.length ? '【確認があります】' : S.state === 'running' ? '' : '【止まっています】') + info.title;
    if (wait.length) {
      turnBox.replaceChildren(...wait.map(a => a.input ? form(a) : h('section', { class: 'sheet turn-card' }, h('header', {}, h('h2', {}, 'この操作をしてよいですか')),
        h('div', { class: 'stack' }, h('pre', { class: 'small', style: 'white-space:pre-wrap;overflow-wrap:anywhere;margin:0' }, a.text), h('div', { class: 'row' },
          [[true, '許す', 'btn main'], [false, '断る', 'btn']].map(([allow, t, cls]) => h('button', { class: cls, onclick: act(async () => { await send('permit', { ask: a.ask, allow }); S.done.add(a.ask); draw(); }) }, t)))))));
      return;
    }
    const sheet = (...kids) => turnBox.replaceChildren(h('section', { class: 'sheet stack' }, ...kids));
    if (S.state === 'running') return sheet(h('p', { class: 'soft small' }, 'いま'), h('p', { class: 'now-line', 'aria-live': 'polite' }, S.now), S.last && prose(S.last), h('p', { class: 'soft small' }, 'この画面を閉じても、仕事は続きます。確かめることができたら、ここに出ます。'));
    if (S.state === 'budget_reached') {
      const n = h('input', { type: 'number', step: '0.1', min: String(info.cost), value: (info.cap + 1).toFixed(2), 'aria-label': '新しい上限（米ドル）' });
      return sheet(h('h2', {}, `費用の上限（${usd(info.cap)}）に達したので、止まっています`), h('p', {}, '上限を上げると、止まった所から続きます。'),
        h('form', { class: 'row', onsubmit: act(async () => { await send('budget', { budget: n.value }); S.state = 'running'; S.now = '続きから始めます'; draw(); refresh(); }) }, n, h('button', { class: 'btn main' }, '上限を上げて続ける')));
    }
    if (S.state === 'terminated') return sheet(h('h2', {}, 'この仕事は閉じています'), S.last && prose(S.last));
    if (S.state === 'end_turn') return sheet(h('h2', {}, finished() ? 'できあがりました' : '止まっています'), S.last && prose(S.last), replyBox(finished() ? '直してほしい所があれば' : '続けるなら、ひとこと送ってください'));
    sheet(h('h2', { class: 'bad' }, S.state === 'refusal' ? '安全の仕組みが、応答を断りました' : '失敗が続いて止まりました'), S.error && h('p', {}, S.error), replyBox('もう一度頼むなら、ひとこと送ってください'));
  }

  function drawResult() {
    const pics = S.files.filter(f => f.image), rest = S.files.filter(f => !f.image), url = f => `/api/jobs/${id}/files/${f.id}`;
    if (!S.files.length) return resultBox.replaceChildren();
    const label = f => { const m = f.name.match(/_p(\d+)_(?:flow-)?(.+)\.png$/); return !m ? f.name : m[2] === 'overview' ? '全体構成' : 'フロー ' + (Number(m[1]) - 1); };
    const pic = pics[Math.min(S.tab, pics.length - 1)];
    fill(resultBox, h('section', { class: 'sheet stack' }, h('h2', {}, finished() ? '成果物' : '途中の図（まだ変わります）'),
      pic && h('div', {}, h('div', { class: 'tabs', role: 'tablist' }, pics.map((f, i) => h('button', { type: 'button', role: 'tab', 'aria-selected': String(f === pic), onclick: () => { S.tab = i; drawResult(); } }, label(f)))),
        h('a', { class: 'view', href: url(pic), target: '_blank', rel: 'noopener', title: '大きく開く' }, h('img', { src: url(pic), alt: label(pic) + 'の図の下見' }))),
      pic && h('p', { class: 'soft small' }, '図は下見です。字の幅などが、Excel・draw.io で開いたときと少し違います。'),
      h('ul', { class: 'files' }, rest.map(f => h('li', {}, h('span', {}, f.name, h('span', { class: 'soft small num' }, `　${Math.max(1, Math.round(f.size / 1024))} KB`)), h('a', { class: 'btn low', href: url(f), download: f.name }, '受け取る'))))));
  }

  function drawLog() {
    const rows = [];
    for (const e of S.log) {                            // 同じことの繰り返しは、1行にまとめる
      const p = rows[rows.length - 1];
      if (p && p.kind === 'work' && e.kind === 'work' && p.text === e.text) { p.n++; continue; }
      rows.push({ ...e, n: 1 });
    }
    logBox.replaceChildren(...rows.slice(-250).reverse().map(e => h('li', {}, h('time', {}, e.at ? new Date(e.at).toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' }) : ''),
      h('span', { class: `clip ${e.kind}${e.kind === 'error' ? ' bad' : ''}` }, e.text + (e.n > 1 ? ` ×${e.n}` : '')))));
  }
  const draw = () => { drawBar(); drawFlow(); drawTurn(); drawLog(); };

  function take(e) {
    if (e.id) { if (ids.has(e.id)) return; ids.add(e.id); }
    const log = text => S.log.push({ kind: e.kind, at: e.at, text });
    if (e.kind === 'work') { if (e.step) { S.step = e.step; for (let i = 1; i <= e.step; i++) S.seen.add(i); } S.now = e.text; log(e.text); }
    else if (e.kind === 'say') { S.last = e.text; log(e.text.replace(/[*`#]/g, '').trim().split(/\n\s*\n/)[0]); }
    else if (e.kind === 'you') log(S.log.length ? 'あなた: ' + e.text : '資料を渡しました');
    else if (e.kind === 'ask' || e.kind === 'permit') { S.asks.set(e.ask, e); log(e.input ? '確かめてほしいこと: ' + e.input.title : '許しを待つ操作があります'); }
    else if (e.kind === 'answered') { S.done.add(e.ask); S.last = ''; log('あなたが答えました'); }
    else if (e.kind === 'stop') log('止めるように伝えました');
    else if (e.kind === 'error') { S.error = e.text; log(e.text); }
    else if (e.kind === 'lost') return toast(e.text);
    else if (e.kind === 'state') { if (info.status !== 'closed') S.state = e.state; if (e.state === 'end_turn') for (const a of S.asks.keys()) S.done.add(a); }   // 中断すると、待っていた問いは閉じる
    else if (e.kind === 'ready') { S.ready = true; draw(); drawResult(); loadFiles().then(drawTurn).catch(() => {}); return; }
    if (!S.ready) return;                               // 履歴を読み終えるまでは、描かない
    if (e.kind === 'cost') return costSoon();
    draw();
    if (e.kind === 'state' && e.state !== 'running') { costSoon(); [1500, 5000].forEach(ms => setTimeout(() => loadFiles().then(drawTurn).catch(() => {}), ms)); }
    if (e.kind === 'work' && e.step >= 7) { clearTimeout(S.fileTimer); S.fileTimer = setTimeout(() => loadFiles().catch(() => {}), 4000); }
  }
  drawBar(); drawFlow();
  const src = new EventSource(`/api/jobs/${id}/events`);
  src.onmessage = m => take(JSON.parse(m.data));
  const onsize = () => { if (wideNow() !== wide) drawFlow(); };
  addEventListener('resize', onsize);
  leave = () => { src.close(); removeEventListener('resize', onsize); clearTimeout(costTimer); };
}

async function route() {
  leave(); leave = () => {}; $('#toast').textContent = '';
  const id = location.hash.match(/^#\/job\/(\w+)$/)?.[1];
  try { await (id ? job(id) : home()); scrollTo(0, 0); } catch (err) { if (err.message) { bar.replaceChildren(); main.replaceChildren(h('section', { class: 'sheet stack' }, h('h1', {}, '開けませんでした'), h('p', {}, err.message), h('p', {}, h('a', { class: 'btn', href: '#/' }, 'はじめの画面へ')))); } }
}
addEventListener('hashchange', route);
route();
