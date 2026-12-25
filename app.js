'use strict';
const $ = s => document.querySelector(s);
const TABS = ['사무실', '메신저', '업무', '결재', '일정'];
let tab = '사무실', data = null, busy = false, loadError = '';
const store = { get: k => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch {} }, del: k => { try { localStorage.removeItem(k); } catch {} } };
let key = store.get('office-key') || '';

/* 화면 요소는 textContent로만 넣어서, 시트에 적힌 글이 코드로 실행되지 않습니다 */
function h(name, props = {}, ...kids) {
  const el = document.createElement(name);
  for (const [k, v] of Object.entries(props)) {
    if (k === 'on') el.addEventListener('click', v);
    else if (k === 'cls') el.className = v;
    else if (v !== false && v != null) el.setAttribute(k, v === true ? '' : v);
  }
  el.append(...kids.flat().filter(x => x !== '' && x != null && x !== false));
  return el;
}

async function api(body) {
  if (!OFFICE.api) throw new Error('서버 주소가 아직 없어요.');
  const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 40000);
  let r;
  try {
    // text/plain이어야 Apps Script가 다른 주소의 요청을 받아줍니다
    const res = await fetch(OFFICE.api, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ ...body, key }), signal: ctl.signal });
    r = await res.json();
  } catch { throw new Error('서버에 연결하지 못했어요. 인터넷을 확인하고 다시 눌러주세요.'); }
  finally { clearTimeout(t); }
  if (!r.ok) { const e = new Error(r.error); e.code = r.code; throw e; }
  return r;
}

function toast(m) { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('on'), m.length > 20 ? 6000 : 2600); }
function logout() { key = ''; data = null; store.del('office-key'); $('#sheet').close(); render(); }

async function refresh(quiet) {
  if (!key || busy) return;
  busy = true; $('#refresh').disabled = true;
  try { data = (await api({ action: 'load' })).data; loadError = ''; if (!quiet) toast('새로 불러왔어요'); }
  catch (e) { if (e.code === 'AUTH') { busy = false; $('#refresh').disabled = false; logout(); return toast(e.message); } loadError = e.message; if (data && !quiet) toast(e.message); }
  busy = false; $('#refresh').disabled = false;
  render();
}

const staffOf = id => data.staff.find(s => s['직원ID'] === id) || { '이름': id || '미정' };
const taskOf = id => data.tasks.find(t => t['업무ID'] === id);
const pending = () => data.reports.filter(r => r['결재상태'] === '대기');
const when = s => (s || '').slice(5, 16).replace('-', '.');
const tag = s => h('span', { cls: 'tag' + (s === '결재 대기' ? ' hot' : ['완료', '반려'].includes(s) ? ' off' : '') }, s);
const empty = (m, btn) => h('div', { cls: 'empty' }, h('p', {}, m), btn);

function render() {
  const m = $('#main');
  $('#nav').hidden = !key; $('#refresh').hidden = !key; $('#nav').style.display = key ? '' : 'none';
  if (!key) { $('#title').textContent = 'AI 사무실'; return m.replaceChildren(login()); }
  $('#title').textContent = tab;
  const n = data ? pending().length : 0;
  $('#nav').replaceChildren(...TABS.map(t => h('button', { 'aria-current': t === tab ? 'page' : null, on: () => { tab = t; render(); scrollTo(0, 0); } }, t, t === '결재' && n ? h('i', {}, String(n)) : '')));
  if (!data) return m.replaceChildren(loadError ? empty(loadError, h('button', { on: () => refresh() }, '다시 시도')) : empty('불러오는 중이에요'));
  m.replaceChildren(...({ '사무실': office, '업무': work, '결재': approve, '메신저': () => [empty('메신저는 다음 단계에서 열려요.')], '일정': () => [empty('일정은 다음 단계에서 열려요.')] })[tab]());
}

function login() {
  const input = h('input', { type: 'password', autocomplete: 'current-password', autocapitalize: 'characters', id: 'key' }), err = h('p', { cls: 'err' });
  const btn = h('button', { cls: 'main wide', type: 'submit', style: 'margin-top:16px' }, '들어가기');
  const f = h('form', { cls: 'card', style: 'margin-top:16px;padding:20px' }, h('h3', {}, '접속키를 입력해 주세요'),
    h('p', { cls: 'sub' }, '구글 시트 메뉴의 AI 사무실 > 접속키 보기에서 확인할 수 있어요.'), h('label', {}, '접속키', input), err, btn);
  f.addEventListener('submit', async e => {
    e.preventDefault(); if (!input.value.trim()) return;
    key = input.value.trim().toUpperCase(); btn.disabled = true; err.textContent = '';
    try { data = (await api({ action: 'load' })).data; store.set('office-key', key); render(); }
    catch (x) { key = ''; err.textContent = x.message; btn.disabled = false; }
  });
  return f;
}

function office() {
  const n = pending().length;
  return [
    n ? h('button', { cls: 'card call', on: () => { tab = '결재'; render(); } }, h('h3', {}, `결재할 보고가 ${n}건 있어요`)) : '',
    ...data.staff.map(s => {
      const mine = data.tasks.filter(t => t['담당직원ID'] === s['직원ID'] && !['완료', '반려'].includes(t['현재상태']));
      const t = mine[mine.length - 1];
      return h('section', { cls: 'card desk' },
        h('div', { cls: 'plate' }, h('b', {}, s['이름']), h('span', {}, `${s['역할']} · ${s['사용앱']}`)),
        h('div', { cls: 'in' }, h('p', { cls: 'sub' }, s['담당업무']),
          h('p', { cls: 'now' }, t ? `${t['제목']} (${t['현재상태']})${mine.length > 1 ? ` 외 ${mine.length - 1}건` : ''}` : '맡은 업무가 없어요'),
          h('button', { cls: 'wide', on: () => newTask(s['직원ID']) }, '업무 지시')));
    }),
    h('p', { cls: 'sub', style: 'text-align:center;margin-top:24px' }, `앱 ${OFFICE.version}  `, h('button', { cls: 'quiet', on: logout }, '이 폰에서 로그아웃'))
  ].filter(Boolean);
}

function work() {
  const list = [...data.tasks].reverse(), add = h('button', { cls: 'main wide', style: 'margin-bottom:16px', on: () => newTask() }, '새 업무 지시');
  if (!list.length) return [add, empty('아직 지시한 업무가 없어요.')];
  const done = t => ['완료', '반려'].includes(t['현재상태']);
  const card = t => h('button', { cls: 'card', on: () => openTask(t['업무ID']) }, h('div', { cls: 'row' }, h('h3', {}, t['제목']), tag(t['현재상태'])),
    h('p', { cls: 'sub' }, [staffOf(t['담당직원ID'])['이름'], t['마감일'] && `${t['마감일'].slice(5).replace('-', '.')} 마감`].filter(Boolean).join(' · ')));
  const a = list.filter(t => !done(t)), b = list.filter(done);
  return [add, ...a.map(card), ...(b.length ? [h('h2', {}, '끝난 업무'), ...b.map(card)] : [])];
}

function approve() {
  const p = pending(), run = data.reports.filter(r => r['결재상태'] === '승인' && r['실행내용'] && r['실행상태'] !== '실행완료');
  const card = r => h('button', { cls: 'card', on: () => openReport(r['보고ID']) }, h('h3', {}, (taskOf(r['업무ID']) || {})['제목'] || '연결된 업무 없음'),
    h('p', {}, r['요약']), h('p', { cls: 'sub' }, `${staffOf(r['직원ID'])['이름']} · ${when(r['보고일시'])}`), r['경고'] ? h('p', { cls: 'warn' }, r['경고']) : '');
  return [...(p.length ? p.map(card) : [empty('결재할 보고가 없어요.')]), ...(run.length ? [h('h2', {}, '승인했고 실행을 기다려요'), ...run.map(card)] : [])];
}

function open(...kids) {
  const d = $('#sheet');
  d.replaceChildren(h('div', { cls: 'row' }, h('span'), h('button', { cls: 'quiet', on: () => d.close() }, '닫기')), ...kids.flat().filter(Boolean));
  if (!d.open) d.showModal(); d.scrollTop = 0;
}

async function send(body, btns, err, msg) {
  if (busy) return; busy = true; btns.forEach(b => b.disabled = true); err.textContent = '';
  try { data = (await api(body)).data; busy = false; $('#sheet').close(); render(); toast(msg); }
  catch (e) { busy = false; btns.forEach(b => b.disabled = false); if (e.code === 'AUTH') return logout(); err.textContent = e.message; }
}

function newTask(id) {
  const sel = h('select', { id: 'who' }, ...data.staff.map(s => h('option', { value: s['직원ID'], selected: s['직원ID'] === id }, `${s['이름']} (${s['역할']})`)));
  const title = h('input', { id: 'ttl', maxlength: 100, required: true }), body = h('textarea', { id: 'bdy', maxlength: 5000 }), due = h('input', { id: 'due', type: 'date' });
  const err = h('p', { cls: 'err' }), ok = h('button', { cls: 'main wide', style: 'margin-top:16px', type: 'submit' }, '지시하기');
  const nonce = Array.from(crypto.getRandomValues(new Uint8Array(6)), n => 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'[n % 32]).join('');
  const f = h('form', {}, h('h3', {}, '업무 지시'), h('label', {}, '누구에게', sel), h('label', {}, '제목', title), h('label', {}, '내용', body), h('label', {}, '마감일 (선택)', due), err, ok);
  f.addEventListener('submit', e => { e.preventDefault(); send({ action: 'createTask', nonce, staffId: sel.value, title: title.value, body: body.value, due: due.value }, [ok], err, `전달했어요. ${staffOf(sel.value)['사용앱']}에서 "내 업무 확인해줘"라고 말하면 시작해요`); });
  open(f);
}

// 글 속의 https 주소만 누를 수 있는 링크로 바꿉니다
const linked = v => v.split(/(https:\/\/[^\s<>"']+)/).map((s, i) => i % 2 ? h('a', { href: s, target: '_blank', rel: 'noopener noreferrer' }, s.replace(/^https:\/\/(www\.)?/, '')) : s);
const box = (t, v) => v ? h('div', { cls: 'box' }, h('h4', {}, t), h('p', { cls: 'text' }, linked(v))) : '';

function openTask(id) {
  const t = taskOf(id), rs = data.reports.filter(r => r['업무ID'] === id).reverse();
  open(h('div', { cls: 'row' }, h('h3', {}, t['제목']), tag(t['현재상태'])), h('p', { cls: 'sub' }, `${staffOf(t['담당직원ID'])['이름']} · ${when(t['등록일시'])} 지시 · ${id}`), box('지시 내용', t['내용']),
    h('h2', {}, '보고'), rs.length ? rs.map(r => h('button', { cls: 'card', on: () => openReport(r['보고ID']) }, h('div', { cls: 'row' }, h('b', {}, r['요약']), tag(r['결재상태'] === '대기' ? '결재 대기' : r['결재상태'])), h('p', { cls: 'sub' }, when(r['보고일시'])))) : h('p', { cls: 'sub' }, '아직 보고가 없어요.'));
}

function openReport(id) {
  const r = data.reports.find(x => x['보고ID'] === id), t = taskOf(r['업무ID']), err = h('p', { cls: 'err' });
  const top = [h('h3', {}, t ? t['제목'] : '연결된 업무 없음'), h('p', { cls: 'sub' }, `${staffOf(r['직원ID'])['이름']} · ${when(r['보고일시'])} 보고`), r['경고'] ? h('p', { cls: 'warn' }, r['경고']) : '',
    box('요약', r['요약']), box('내용', r['내용']), box('승인하면 실행할 일', r['실행내용'] || '없음 (보고만)')];
  if (r['결재상태'] === '대기') {
    const c = h('textarea', { id: 'cmt', maxlength: 2000, style: 'min-height:80px' }), bs = [];
    const go = (d, m) => () => send({ action: 'decide', reportId: id, decision: d, comment: c.value, seen: r['지문'] }, bs, err, m);
    bs.push(h('button', { cls: 'main full', on: go('승인', '승인했어요') }, '승인'), h('button', { on: () => { if (!c.value.trim()) { err.textContent = '무엇을 고칠지 의견에 적어주세요.'; return c.focus(); } go('수정요청', '수정을 요청했어요')(); } }, '수정 요청'), h('button', { cls: 'danger', on: go('반려', '반려했어요') }, '반려'));
    return open(top, h('label', {}, '의견 (수정 요청은 꼭 적어주세요)', c), err, h('div', { cls: 'acts' }, bs));
  }
  const rest = [h('div', { cls: 'box' }, h('span', { cls: 'stamp' }, r['결재상태'] === '수정요청' ? '수정 요청' : r['결재상태']), h('p', { cls: 'sub' }, when(r['결재일시'])), r['결재의견'] ? h('p', { cls: 'text' }, r['결재의견']) : '')];
  if (r['결재상태'] === '승인' && r['실행내용']) {
    if (r['실행상태'] === '실행완료') rest.push(box('실행 결과', `${when(r['실행일시'])} ${r['실행결과']}`));
    else { const b = h('button', { cls: 'main wide', style: 'margin-top:16px', on: () => send({ action: 'markDone', reportId: id }, [b], err, '실행 완료로 기록했어요') }, '내가 직접 실행했어요'); rest.push(err, b); }
  }
  open(top, rest);
}

$('#refresh').addEventListener('click', () => refresh());
document.addEventListener('visibilitychange', () => { if (!document.hidden && !$('#sheet').open) refresh(true); });
if ('serviceWorker' in navigator) {
  const had = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' });
  // 새 버전이 깔리면 자동으로 다시 열기 (글을 쓰는 중이면 닫을 때까지 기다림)
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (!had) return; const d = $('#sheet'); d.open ? d.addEventListener('close', () => location.reload(), { once: true }) : location.reload(); });
}
render(); refresh(true);
