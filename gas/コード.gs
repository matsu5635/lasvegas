/**
 * ラスベガス計算 — 中継サーバー（GAS）
 *
 * 画面（GitHub Pages）から呼ばれて、
 *   ・スコアをスプレッドシートにためる／皆に同じデータを返す
 *   ・カートナビの写真を Gemini に読ませる
 * を行う。
 *
 * 名前をフルネームで出すには、スプレッドシートの「名簿」シートに
 *   A列＝組（1 か 2。空でもよい）、B列＝氏名（例：山田 太郎）
 * を入れておく。カートナビの名前（名字だけ・カタカナなど）を名簿のフルネームに直す。
 *
 * 最初に1回だけ：関数「setup」を選んで ▷実行 → スプレッドシートが作られる。
 * スクリプトのプロパティに入れるもの：
 *   PASSCODE        合言葉（setup が仮の値を入れる。変えてよい）
 *   GEMINI_API_KEY  Google AI Studio で作ったキー
 *   GEMINI_MODEL    （なくてよい）使う Gemini の名前。提供終了でエラーが出たらここを書き換える
 */

const CONFIG = {
  SHEET_FILE_NAME: 'ラスベガス計算_データ',
  SHEET_STATE: 'ラウンド',        // A1 に今のラウンドの中身（JSON）
  SHEET_VIEW: 'スコア表',          // 人が見る用（保存のたびに書き直す）
  SHEET_ARCHIVE: '過去のラウンド', // 「新しいラウンド」で前の中身をここへ
  SHEET_ROSTER: '名簿',            // A列＝組（1か2）、B列＝氏名（フルネーム）
  GEMINI_MODEL: 'gemini-2.5-flash',
  MAX_IMAGES: 4,
  H: 18,
};

/* ========== 最初に1回だけ実行 ========== */
function setup() {
  const p = PropertiesService.getScriptProperties();
  const ss = ss_();
  [CONFIG.SHEET_STATE, CONFIG.SHEET_VIEW, CONFIG.SHEET_ARCHIVE].forEach(n => {
    if (!ss.getSheetByName(n)) ss.insertSheet(n);
  });
  if (!ss.getSheetByName(CONFIG.SHEET_ROSTER)) ss.insertSheet(CONFIG.SHEET_ROSTER).getRange('A1:B1').setValues([['組', '氏名']]);
  const first = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  ss.setSpreadsheetTimeZone('Asia/Tokyo');
  if (!p.getProperty('PASSCODE')) p.setProperty('PASSCODE', 'matsuhisa1205');
  if (!ss.getSheetByName(CONFIG.SHEET_STATE).getRange('A1').getValue()) save_(blankState_());
  Logger.log('スプレッドシート: ' + ss.getUrl());
  Logger.log('合言葉（PASSCODE）: ' + p.getProperty('PASSCODE'));
  Logger.log(p.getProperty('GEMINI_API_KEY') ? 'Gemini のキー: 入っています' : 'Gemini のキー: まだです。スクリプトのプロパティに GEMINI_API_KEY を入れてください');
}

/* ========== Gemini のキーが使えるか試す（任意） ========== */
function testGemini() {
  const r = gemini_([{ text: '「OK」とだけ JSON で返してください。形: {"ok":"OK"}' }]);
  Logger.log(JSON.stringify(r));
}

/* ========== 入口 ========== */
function doGet() {
  return out_({ ok: true, app: 'lasvegas' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  const pass = PropertiesService.getScriptProperties().getProperty('PASSCODE') || '';
  if (!pass || String(req.code || '') !== pass) return out_({ ok: false, error: 'passcode' });
  try {
    switch (req.action) {
      case 'get':
        return out_({ ok: true, state: load_() });
      case 'saveGroup':
        return out_({ ok: true, state: locked_(() => {
          const s = load_();
          const gi = req.gi === 1 ? 1 : 0;
          const rev = (s.groups[gi].rev || 0) + 1;
          s.groups[gi] = cleanGroup_(req.group);
          s.groups[gi].rev = rev;
          save_(s);
          return s;
        }) });
      case 'saveSettings':
        return out_({ ok: true, state: locked_(() => {
          const s = load_();
          const rev = (s.setRev || 0) + 1;
          Object.assign(s, cleanSettings_(req.settings || {}));
          s.setRev = rev;
          save_(s);
          return s;
        }) });
      case 'reset':
        return out_({ ok: true, state: locked_(() => {
          const old = load_();
          const sh = ss_().getSheetByName(CONFIG.SHEET_ARCHIVE);
          sh.appendRow([Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'), JSON.stringify(old)]);
          const s = blankState_();
          ['mode', 'rule', 'prize'].forEach(k => s[k] = old[k]);
          s.np = { holes: old.np.holes, amt: old.np.amt, who: [null, null] };
          s.groups.forEach((g, i) => g.rev = (old.groups[i].rev || 0) + 1);
          s.setRev = (old.setRev || 0) + 1;
          save_(s);
          return s;
        }) });
      case 'read':
        return out_({ ok: true, result: readScore_(req.images, req.names, req.gi) });
      default:
        return out_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return out_({ ok: false, error: 'server', message: String(err && err.message || err).slice(0, 300) });
  }
}

/* ========== 写真の読み取り ========== */
function readScore_(images, names, gi) {
  if (!Array.isArray(images) || !images.length) throw new Error('写真がありません');
  const imgs = images.slice(0, CONFIG.MAX_IMAGES).map(String).filter(b => /^[A-Za-z0-9+/=]+$/.test(b) && b.length < 8e6);
  if (!imgs.length) throw new Error('写真の形式が違います');
  let prompt =
    'これはゴルフ場のカートナビ（またはスコアカード）のスコア画面の写真です。写っているプレーヤー（最大4人）の各ホールの打数と、各ホールのパーを読み取ってください。\n' +
    '決まり:\n' +
    '- ホール1〜18の順に並べる。写真が前半（OUT・1〜9番）と後半（IN・10〜18番）に分かれていれば合わせる。写っていないホールは null。\n' +
    '- OUT・IN・TOTAL・合計・パット数の欄は入れない。打数だけ。\n' +
    '- 打数がパーとの差（+1、0、-1、E など）で表示されている場合は、パーを足して打数に直す。\n' +
    '- 読めない数字は推測せず null。\n' +
    '- プレーヤーは画面の上から（または左から）の順。名前が読めなければ空文字。\n' +
    '- out・in には、その人の OUT（前半）・IN（後半）の合計欄に書かれている数字をそのまま入れる（自分で足し算しない。欄が写っていなければ null）。\n' +
    '- row には、その人が画面の上から何行目か（1〜4）を入れる。\n' +
    '返事は次の形の JSON だけ: {"players":[{"name":"","row":1,"scores":[18個],"out":null,"in":null}],"par":[18個]}';
  const n = Array.isArray(names) ? names.map(x => String(x || '').trim().slice(0, 12)) : [];
  prompt += '\n- 数字は1つずつ確かめる。OUT・IN・合計の欄が写っていれば、読んだ打数の足し算がその欄と合うか確かめ、合わなければ読み直す。';
  const want = String((Number(gi) || 0) + 1);
  const roster = roster_();
  if (n.length === 4 && n.every(Boolean)) {
    prompt += '\nこのカートの4人は、次の順です: 1.' + n[0] + ' 2.' + n[1] + ' 3.' + n[2] + ' 4.' + n[3] +
      '\nカートナビの名前はカタカナ・ひらがな・ローマ字・名字だけ・下の名前だけのことがあります。読みを照らし合わせて、players をこの1〜4の順に並べ替えてください。対応が分からない人がいれば、画面の順のままにしてください。';
  }
  if (roster.length) {
    prompt += '\n参加者の名簿（フルネーム）: ' + roster.map(r => (r.g ? r.g + '組 ' : '') + r.n).join('、') +
      '\n各 player の name には、カートナビの名前に当たる名簿の人のフルネームを、名簿の書き方のまま入れてください（カタカナや名字だけでも、読みで照らし合わせる）。' +
      '\nカートナビに下の名前も出ているときは、名字と下の名前の両方が合う人だけを当てる。同じ名字の人が何人もいて下の名前が無いときは、' + want + '組の人を選ぶ。当たる人がいなければ、カートナビの名前のまま。';
  } else if (n.length === 4 && n.every(Boolean)) {
    prompt += '\nname にはカートナビに出ている名前をそのまま入れてください。';
  }
  // 読み違いを見つけるため、同じ写真を「ホールごとに縦に」も読ませ、2つを照らし合わせる（同時に送るので待ち時間は変わらない）
  const promptCol =
    'これはゴルフ場のカートナビ（またはスコアカード）のスコア画面の写真です。ホールの列ごとに、縦に読んでください。\n' +
    '決まり:\n' +
    '- 1番から18番まで、ホール1つずつ、その列のパーと、上から1行目〜4行目のプレーヤーの打数を読む。写真が前半（OUT）と後半（IN）に分かれていれば合わせる。写っていないホールは入れない。\n' +
    '- OUT・IN・TOTAL・合計・パット数の列は入れない。\n' +
    '- 打数がパーとの差（+1、0、-1、E など）で表示されている場合は、パーを足して打数に直す。\n' +
    '- 読めない数字は推測せず null。プレーヤーの行の順は、画面の上からの順のまま変えない。\n' +
    '返事は次の形の JSON だけ: {"holes":[{"hole":1,"par":4,"scores":[1行目,2行目,3行目,4行目]}]}';
  const img = imgs.map(b => ({ inline_data: { mime_type: 'image/jpeg', data: b } }));
  const both = geminiAll_([[{ text: prompt }].concat(img), [{ text: promptCol }].concat(img)]);
  const res = both[0];
  if (res instanceof Error) throw res;
  if (res && Array.isArray(res.players) && both[1] && !(both[1] instanceof Error) && Array.isArray(both[1].holes)) {
    const col = {};
    both[1].holes.forEach(x => { if (x && x.hole >= 1 && x.hole <= CONFIG.H && Array.isArray(x.scores)) col[x.hole - 1] = x.scores; });
    const num = v => { const k = parseInt(String(v), 10); return k >= 1 && k <= 20 ? k : null; };
    const doubt = [];
    res.players.slice(0, 4).forEach((pl, i) => {
      if (!pl || !Array.isArray(pl.scores)) return;
      const r = (Number(pl.row) >= 1 && Number(pl.row) <= 4 ? Number(pl.row) : i + 1) - 1;
      for (let h = 0; h < CONFIG.H; h++) {
        if (!col[h]) continue;
        const a = num(pl.scores[h]), b = num(col[h][r]);
        if (a !== b) doubt.push([i, h]);
      }
    });
    res.doubt = doubt;
  }
  if (roster.length && res && Array.isArray(res.players)) {
    const sq = x => String(x || '').replace(/[\s　]/g, '');
    const count = {};
    res.players.forEach(pl => {
      if (!pl || typeof pl.name !== 'string' || !pl.name.trim()) return;
      const k = sq(pl.name);
      let hit = roster.filter(r => sq(r.n) === k);
      if (!hit.length) {
        // 念のため：名字だけで返ってきたら、名簿で1人に決まるときだけフルネームに直す（同じ名字は、この組の人を優先）
        hit = roster.filter(r => sq(r.n).startsWith(k));
        if (hit.length > 1) hit = hit.filter(r => r.g === want);
        if (hit.length !== 1) return;
        pl.name = hit[0].n;
      }
      if (hit.length === 1 && hit[0].g) count[hit[0].g] = (count[hit[0].g] || 0) + 1;
    });
    // 写真の人がほとんど別の組の人なら、そのことを画面に知らせる
    const top = Object.keys(count).sort((a, b) => count[b] - count[a])[0];
    if (top && top !== want && count[top] >= 2 && count[top] > (count[want] || 0)) res.groupHint = Number(top);
  }
  return res;
}

/* 名簿：[{g:'1', n:'氏名'}]（g は組。空でもよい）。シートが無ければ空 */
function roster_() {
  try {
    const sh = ss_().getSheetByName(CONFIG.SHEET_ROSTER);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues()
      .map(r => ({ g: String(r[0]).replace(/[^\d]/g, ''), n: String(r[1]).trim().slice(0, 12) }))
      .filter(r => r.n).slice(0, 40);
  } catch (e) {
    return [];
  }
}

function gemini_(parts) {
  const r = geminiAll_([parts])[0];
  if (r instanceof Error) throw r;
  return r;
}

/* 何通かを同時に Gemini に送る。返事は順に、読めた JSON か Error */
function geminiAll_(list) {
  const p = PropertiesService.getScriptProperties();
  const key = p.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Gemini のキー（GEMINI_API_KEY）が入っていません');
  const model = p.getProperty('GEMINI_MODEL') || CONFIG.GEMINI_MODEL;
  const gen = { responseMimeType: 'application/json', temperature: 0 };
  gen.thinkingConfig = /^gemini-[3-9]/.test(model) ? { thinkingLevel: 'low' } : { thinkingBudget: 2048 };
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  const reqs = list.map(parts => ({
    url: url,
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: gen }),
    muteHttpExceptions: true,
  }));
  return UrlFetchApp.fetchAll(reqs).map(res => {
    try {
      const code = res.getResponseCode();
      const body = res.getContentText();
      if (code !== 200) return new Error('Gemini ' + code + ': ' + body.slice(0, 200));
      const j = JSON.parse(body);
      const text = (((j.candidates || [])[0] || {}).content || {}).parts
        ? j.candidates[0].content.parts.map(x => x.text || '').join('') : '';
      const m = text.match(/\{[\s\S]*\}/);
      if (!m) return new Error('読み取り結果が空でした');
      return JSON.parse(m[0]);
    } catch (e) {
      return e instanceof Error ? e : new Error(String(e));
    }
  });
}

/* ========== データ ========== */
function ss_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create(CONFIG.SHEET_FILE_NAME);
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function blankGroup_() {
  const H = CONFIG.H, R = [...Array(H).keys()];
  return { names: ['', '', '', ''], par: Array(H).fill(null), scores: [0, 1, 2, 3].map(() => Array(H).fill(null)), pair: R.map(h => h % 3 + 1), rev: 0 };
}
function blankState_() {
  return { mode: 4, rule: { flip: true, cancel: true, yen: 0 }, prize: [0, 0, 0], np: { holes: [null, null], amt: 0, who: [null, null] }, groups: [blankGroup_(), blankGroup_()], setRev: 0 };
}

function load_() {
  const v = ss_().getSheetByName(CONFIG.SHEET_STATE).getRange('A1').getValue();
  if (!v) return blankState_();
  const s = JSON.parse(v);
  return Object.assign(blankState_(), s);
}

function save_(s) {
  const ss = ss_();
  ss.getSheetByName(CONFIG.SHEET_STATE).getRange('A1').setValue(JSON.stringify(s));
  try { writeView_(ss, s); } catch (e) { /* 見る用の表が書けなくても保存は止めない */ }
}

function writeView_(ss, s) {
  const sh = ss.getSheetByName(CONFIG.SHEET_VIEW);
  const H = CONFIG.H, L = 'ABCDEFGH';
  const rows = [['更新', Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')].concat(Array(H - 1).fill(''))];
  const gs = s.mode === 8 ? [0, 1] : [0];
  gs.forEach(gi => {
    const g = s.groups[gi];
    rows.push([(gi + 1) + '組目'].concat([...Array(H).keys()].map(h => (h + 1) + '番')));
    rows.push(['パー'].concat(g.par.map(v => v || '')));
    g.names.forEach((n, p) => rows.push([L[gi * 4 + p] + ' ' + (n || '')].concat(g.scores[p].map(v => v || ''))));
    rows.push(['ペア'].concat(g.pair.map(q => L[gi * 4] + L[gi * 4 + q])));
    rows.push(Array(H + 1).fill(''));
  });
  sh.clearContents();
  sh.getRange(1, 1, rows.length, H + 1).setValues(rows);
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ========== 受け取った値の点検 ========== */
function int_(v, lo, hi) {
  const n = parseInt(v, 10);
  return n >= lo && n <= hi ? n : null;
}
function cleanGroup_(g) {
  const H = CONFIG.H, b = blankGroup_();
  g = g || {};
  const names = Array.isArray(g.names) ? g.names : [];
  b.names = [0, 1, 2, 3].map(i => String(names[i] || '').slice(0, 12));
  const par = Array.isArray(g.par) ? g.par : [];
  b.par = [...Array(H).keys()].map(h => int_(par[h], 3, 6));
  const sc = Array.isArray(g.scores) ? g.scores : [];
  b.scores = [0, 1, 2, 3].map(p => [...Array(H).keys()].map(h => int_((sc[p] || [])[h], 1, 20)));
  const pair = Array.isArray(g.pair) ? g.pair : [];
  b.pair = [...Array(H).keys()].map(h => int_(pair[h], 1, 3) || (h % 3 + 1));
  return b;
}
function cleanSettings_(x) {
  const r = {};
  if (x.mode === 4 || x.mode === 8) r.mode = x.mode;
  if (x.rule) r.rule = { flip: !!x.rule.flip, cancel: !!x.rule.cancel, yen: int_(x.rule.yen, 0, 1e6) || 0 };
  if (Array.isArray(x.prize)) r.prize = [0, 1, 2].map(i => int_(x.prize[i], 0, 1e7) || 0);
  if (x.np) {
    const h = Array.isArray(x.np.holes) ? x.np.holes : [], w = Array.isArray(x.np.who) ? x.np.who : [];
    r.np = { holes: [0, 1].map(i => int_(h[i], 1, 18)), amt: int_(x.np.amt, 0, 1e6) || 0, who: [0, 1].map(i => int_(w[i], -1, 7)) };
  }
  return r;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
