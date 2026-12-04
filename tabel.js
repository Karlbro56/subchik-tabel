// Subchik tabel — kompyuterda ishlaydigan dastur.
// Botda "🧾 Subchik tabel" bosilganda: bot hisobot guruhidan eslab qolgan bugungi rasm/ZIP/matnlarni
// bot orqali yuklaydi (kompyuter Telegramga to'g'ridan-to'g'ri ulanmaydi), Claude Code (claude -p) ga
// VAZIFA.md bo'yicha Excelni tayyorlatadi va natijani botga qaytaradi.
//
// Fayllar:
//   config.json  — bot manzili va maxfiy kalit (TABEL_KEY bilan bir xil). HECH KIMGA BERMANG.
//   VAZIFA.md    — Claude uchun ko'rsatma (Bloknotda o'zgartirsa bo'ladi)
//   asos/        — oxirgi tayyor Excel (keyingi kun shu asosda yangilanadi)
//   ish/SANA_N/  — har bir ishning papkasi: rasmlar, matnlar, natija, Claude jurnali
const fs = require('fs');
const path = require('path');
const { spawn, spawnSync } = require('child_process');

const DIR = __dirname;
const CONFIG = path.join(DIR, 'config.json');
const VAZIFA = path.join(DIR, 'VAZIFA.md');
const ASOS = path.join(DIR, 'asos');
const ISH = path.join(DIR, 'ish');
const POLL_MS = 15 * 1000;
const CLAUDE_TIMEOUT_MS = 75 * 60 * 1000;
const TZ = 5 * 3600 * 1000; // Toshkent
// Claude Code shu papkaning ichiga o'rnatilgan (claude-cli); bo'lmasa PATH dagi "claude" ishlatiladi
const LOCAL_CLAUDE = path.join(DIR, 'claude-cli', 'node_modules', '.bin', 'claude.cmd');
const CLAUDE = fs.existsSync(LOCAL_CLAUDE) ? `"${LOCAL_CLAUDE}"` : 'claude';
const WIN = process.platform === 'win32';
// --once: bitta vazifani bajarib chiqib ketadi (GitHub Actions uchun); asos Excel botdan olinadi
const ONCE = process.argv.includes('--once');

const readJson = (file, fallback) => { try { return JSON.parse(fs.readFileSync(file, 'utf8')); } catch { return fallback; } };
const time = () => new Date().toLocaleTimeString('uz-UZ', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
const log = (s) => console.log(`[${time()}] ${s}`);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const p2 = (n) => String(n).padStart(2, '0');

// Toshkent bo'yicha bugungi sana
function today() {
  const d = new Date(Date.now() + TZ);
  const y = d.getUTCFullYear(), m = d.getUTCMonth() + 1, day = d.getUTCDate();
  return { iso: `${y}-${p2(m)}-${p2(day)}`, uz: `${p2(day)}.${p2(m)}.${y}` };
}
const hhmm = (ts) => { const t = new Date(ts + TZ); return `${p2(t.getUTCHours())}:${p2(t.getUTCMinutes())}`; };

// ---------- Bot bilan aloqa ----------
const config = readJson(CONFIG, {});
if (process.env.BOT_URL) config.bot_url = process.env.BOT_URL;
if (process.env.TABEL_KEY) config.tabel_key = process.env.TABEL_KEY;
async function api(pathname, options = {}) {
  const res = await fetch(config.bot_url + pathname, { ...options, headers: { 'x-tabel-key': config.tabel_key, ...(options.headers || {}) } });
  const json = await res.json().catch(() => ({ ok: false, error: `HTTP ${res.status}` }));
  if (!res.ok || !json.ok) throw new Error(json.error || `HTTP ${res.status}`);
  return json;
}
async function download(fileId) {
  const res = await fetch(`${config.bot_url}/tabel/file?id=${encodeURIComponent(fileId)}`, { headers: { 'x-tabel-key': config.tabel_key } });
  if (!res.ok) throw new Error(`faylni yuklab bo'lmadi (HTTP ${res.status})`);
  return Buffer.from(await res.arrayBuffer());
}
const progress = (id, text) => api('/tabel/progress', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ id, text }) }).catch((e) => log(`Botga xabar ketmadi: ${e.message}`));
// extra: { details: [...], blobs: [{ key, path }] } — obyektlar bo'yicha izoh va ZIP ichidagi rasmlar
async function done(id, ok, text, filePath, extra) {
  for (let i = 0; i < 5; i++) {
    try {
      const form = new FormData();
      form.append('id', String(id));
      form.append('ok', ok ? '1' : '0');
      form.append('text', text);
      if (filePath) form.append('file', new Blob([fs.readFileSync(filePath)]), path.basename(filePath));
      if (extra && extra.details) {
        form.append('details', JSON.stringify(extra.details));
        for (const b of extra.blobs || []) { try { form.append(b.key, new Blob([fs.readFileSync(b.path)]), path.basename(b.path)); } catch {} }
      }
      await api('/tabel/done', { method: 'POST', body: form });
      return;
    } catch (e) { log(`Natijani yuborib bo'lmadi (${e.message}), qayta urinaman...`); await sleep(10000); }
  }
}

// ---------- Guruhdagi bugungi materiallar (bot orqali) ----------
function unzip(zipPath, dest) {
  fs.mkdirSync(dest, { recursive: true });
  if (!WIN) {
    const u = spawnSync('unzip', ['-o', '-q', zipPath, '-d', dest], { encoding: 'utf8' });
    if (u.status !== 0) throw new Error((u.stderr || 'ZIP ochilmadi').trim());
    return;
  }
  const r = spawnSync('powershell.exe', ['-NoProfile', '-Command', `Expand-Archive -LiteralPath '${zipPath.replace(/'/g, "''")}' -DestinationPath '${dest.replace(/'/g, "''")}' -Force`], { encoding: 'utf8' });
  if (r.status !== 0) throw new Error((r.stderr || 'ZIP ochilmadi').trim());
}

function countImages(dir) {
  let c = 0;
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) c += countImages(p);
    else if (/\.(jpe?g|png|webp|heic|bmp)$/i.test(e.name)) c += 1;
  }
  return c;
}

async function collect(workDir, day) {
  const { files } = await api(`/tabel/files?day=${day.iso}`);
  const imgDir = path.join(workDir, 'rasmlar');
  fs.mkdirSync(imgDir, { recursive: true });
  const texts = [];
  const problems = [];
  // Keyin "bu obyekt qaysi rasmdan olingan" deb so'ralganda asl rasmni topish uchun:
  // fayl yo'li (rasmlar/...) -> Telegram file_id; yozma xabarlar vaqti bilan
  const sources = { files: {}, texts: [] };
  let zips = 0, n = 0;
  for (const f of files) {
    const at = hhmm(f.ts);
    if (f.text) { texts.push(`[${at}] ${f.sender || ''}: ${f.text}`); sources.texts.push({ at, text: `[${at}] ${f.sender || ''}: ${f.text}` }); }
    if (!f.file_id) continue;
    n += 1;
    const base = `${p2(n)}_${at.replace(':', '')}`;
    if (f.size && f.size > 20 * 1024 * 1024) { problems.push(`${f.name || base} — 20 MB dan katta, bot yuklay olmaydi`); continue; }
    try {
      const bytes = await download(f.file_id);
      if (f.kind === 'photo') { fs.writeFileSync(path.join(imgDir, `${base}.jpg`), bytes); sources.files[`rasmlar/${base}.jpg`] = { id: f.file_id, photo: true }; continue; }
      const safe = (f.name || `${base}.bin`).replace(/[\\/:*?"<>|]/g, '_');
      const target = path.join(imgDir, `${base}_${safe}`);
      fs.writeFileSync(target, bytes);
      if (/\.zip$/i.test(safe)) { unzip(target, path.join(imgDir, `${base}_zip`)); fs.unlinkSync(target); zips += 1; }
      else sources.files[`rasmlar/${base}_${safe}`] = { id: f.file_id, photo: false };
    } catch (e) { problems.push(`${f.name || base}: ${e.message}`); }
  }
  fs.writeFileSync(path.join(workDir, 'matnlar.txt'), texts.join('\n\n') || '(bugun matnli xabar yo\'q)', 'utf8');
  return { zips, texts: texts.length, images: countImages(imgDir), problems, sources };
}

// natija.json dagi "obyektlar" -> bot uchun izohlar (hisobotdagi tartib bilan, 1, 2, 3 ...)
const normName = (s) => String(s || '').replace(/^\s*Проект\s+/i, '').replace(/["«»'`]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
function buildDetails(workDir, objs, natija, sources) {
  const list = Array.isArray(natija.obyektlar) ? natija.obyektlar : [];
  const byName = new Map(list.map((o) => [normName(o.nom), o]));
  const blobs = [];
  const blobKey = new Map();
  const details = objs.map(([nom, jami]) => {
    const o = byName.get(normName(nom)) || list.find((x) => normName(x.nom).includes(normName(nom)) || normName(nom).includes(normName(x.nom))) || {};
    const rasmlar = [];
    const matnlar = [];
    for (const m of Array.isArray(o.manbalar) ? o.manbalar : []) {
      const s = String(m).trim();
      const tm = s.match(/^matn\s*(\d{1,2}):?(\d{2})/i);
      if (tm) {
        const at = `${p2(tm[1])}:${tm[2]}`;
        for (const t of sources.texts) if (t.at === at && !matnlar.includes(t.text)) matnlar.push(t.text);
        continue;
      }
      const wd = workDir.replace(/\\/g, '/');
      let rel = s.replace(/\\/g, '/');
      if (rel.toLowerCase().startsWith(wd.toLowerCase())) rel = rel.slice(wd.length);
      rel = rel.replace(/^\.\//, '').replace(/^\/+/, '');
      if (!rel.startsWith('rasmlar/') && fs.existsSync(path.join(workDir, 'rasmlar', rel))) rel = `rasmlar/${rel}`;
      const known = sources.files[rel];
      if (known) { if (!rasmlar.includes(known.id)) rasmlar.push(known.id); continue; }
      // ZIP ichidagi rasm: Telegram'da alohida fayli yo'q — rasmning o'zi botga yuboriladi
      const abs = path.join(workDir, rel);
      if (!abs.startsWith(workDir) || !/\.(jpe?g|png|webp)$/i.test(rel) || !fs.existsSync(abs)) continue;
      if (!blobKey.has(rel)) {
        const p = shrink(abs, workDir, blobs.length);
        if (!p) continue;
        blobKey.set(rel, `r${blobs.length}`);
        blobs.push({ key: `r${blobs.length}`, path: p });
      }
      const k = `blob:${blobKey.get(rel)}`;
      if (!rasmlar.includes(k)) rasmlar.push(k);
    }
    return { nom, jami, izoh: String(o.izoh || 'Karl bu obyekt uchun izoh yozmadi.'), rasmlar: rasmlar.slice(0, 10), matnlar: matnlar.slice(0, 5) };
  });
  return { details, blobs };
}

// Katta rasmni kichraytiradi (bot bazasiga 1.9 MB dan katta fayl sig'maydi)
function shrink(abs, workDir, i) {
  try {
    if (fs.statSync(abs).size <= 1800000 && /\.jpe?g$/i.test(abs)) return abs;
    const out = path.join(workDir, `_izoh_${i}.jpg`);
    const code = `from PIL import Image, ImageOps; im = ImageOps.exif_transpose(Image.open(r'''${abs}''')).convert('RGB'); im.thumbnail((2000, 2000)); im.save(r'''${out}''', 'JPEG', quality=80)`;
    const r = spawnSync(findPython(), ['-c', code], { encoding: 'utf8' });
    return r.status === 0 && fs.existsSync(out) && fs.statSync(out).size <= 1900000 ? out : null;
  } catch { return null; }
}

// ---------- Claude ----------
function latestBase() {
  if (!fs.existsSync(ASOS)) return null;
  const xs = fs.readdirSync(ASOS).filter((f) => /\.xlsx$/i.test(f) && !f.startsWith('~$'))
    .map((f) => ({ f, t: fs.statSync(path.join(ASOS, f)).mtimeMs })).sort((a, b) => b.t - a.t);
  return xs.length ? path.join(ASOS, xs[0].f) : null;
}

// Botda saqlangan oxirgi tayyor Excelni asos papkasiga yuklaydi
async function fetchBase() {
  const res = await fetch(`${config.bot_url}/tabel/base`, { headers: { 'x-tabel-key': config.tabel_key } });
  if (!res.ok) return null;
  const name = path.basename(decodeURIComponent(res.headers.get('x-name') || 'tabel.xlsx'));
  fs.mkdirSync(ASOS, { recursive: true });
  const p = path.join(ASOS, name);
  fs.writeFileSync(p, Buffer.from(await res.arrayBuffer()));
  return p;
}

function findPython() {
  if (!WIN) return 'python3';
  const base = path.join(process.env.LOCALAPPDATA || '', 'Programs', 'Python');
  try {
    const dirs = fs.readdirSync(base).filter((d) => /^Python3\d+/i.test(d)).sort().reverse();
    for (const d of dirs) {
      const p = path.join(base, d, 'python.exe');
      if (fs.existsSync(p)) return p;
    }
  } catch {}
  return 'python';
}

function runClaude(workDir, prompt) {
  return new Promise((resolve) => {
    const logFile = fs.createWriteStream(path.join(workDir, 'claude-jurnal.txt'));
    const args = ['-p', '--output-format', 'text', '--permission-mode', 'acceptEdits',
      '--allowedTools', '"Read,Write,Edit,Glob,Grep,Bash(python:*),Bash(python3:*),Bash(py:*),PowerShell(python:*),PowerShell(py:*)"'];
    const child = spawn([CLAUDE, ...args].join(' '), { cwd: workDir, shell: true, env: { ...process.env, DISABLE_AUTOUPDATER: '1' } });
    let out = '';
    const timer = setTimeout(() => { log('Claude juda uzoq ishladi — to\'xtatyapman.'); child.kill(); }, CLAUDE_TIMEOUT_MS);
    child.stdout.on('data', (d) => { out += d; logFile.write(d); });
    child.stderr.on('data', (d) => { out += d; logFile.write(d); });
    child.on('close', (code) => { clearTimeout(timer); logFile.end(); resolve({ code, out }); });
    child.on('error', (e) => { clearTimeout(timer); logFile.end(); resolve({ code: -1, out: `claude ishga tushmadi: ${e.message}` }); });
    child.stdin.end(prompt);
  });
}

async function runJob(job) {
  const day = today();
  const workDir = path.join(ISH, `${day.iso}_${job.id}`);
  fs.mkdirSync(workDir, { recursive: true });
  log(`Vazifa #${job.id}: ish papkasi ${workDir}`);
  try {
    const asl = latestBase();
    if (!asl) throw new Error(`asos papkasida Excel yo'q. Oxirgi "Табель_суб__орг-ций_*.xlsx" faylini shu papkaga qo'ying:\n${ASOS}`);
    // Claude ish papkasidan tashqariga chiqmasligi uchun asos nusxasi shu yerga qo'yiladi
    fs.mkdirSync(path.join(workDir, 'asos'), { recursive: true });
    fs.copyFileSync(asl, path.join(workDir, 'asos', path.basename(asl)));
    const base = `./asos/${path.basename(asl)}`;

    const got = await collect(workDir, day);
    log(`Yuklandi: ${got.images} ta rasm (${got.zips} ta ZIP ochildi), ${got.texts} ta matn`);
    const warn = got.problems.length ? `\n⚠️ Olinmagan fayllar:\n${got.problems.join('\n')}` : '';
    if (!got.images && !got.texts) throw new Error(`Bugun (${day.uz}) guruhdan rasm ham, yozma hisobot ham olinmadi.${warn}`);
    await progress(job.id, `📥 Guruhdan olindi: ${got.images} ta rasm${got.zips ? ` (${got.zips} ta ZIP ichidan ham)` : ''}, ${got.texts} ta yozma xabar.${warn}\n🤖 Karl o'qishni boshladi...`);

    const vazifa = fs.readFileSync(VAZIFA, 'utf8');
    const prompt = [
      '# BOT REJIMI (bu bo\'lim quyidagi VAZIFA dagi fayl/berish qoidalaridan USTUN turadi)',
      `- Bugungi sana: ${day.uz}.`,
      `- Asos Excel (faqat o'qish uchun, uni o'zgartirma): ${base}`,
      '- Bugungi rasmlar: ./rasmlar papkasida (ZIPlar allaqachon ochilgan, ichki papkalarni ham ko\'r).',
      '- Guruhdagi bugungi YOZMA xabarlar: ./matnlar.txt. Ba\'zi obyektlar hisobotini rasm emas, matn qilib yozadi — bunday yozma hisobot ham rasm bilan TENG manba: undagi obyekt, firma va sonlarni xuddi rasmdagidek qoidalar bo\'yicha ol. Hisobotga aloqasi yo\'q xabarlarni (salomlashish, savol va h.k.) e\'tiborsiz qoldir. Bir obyekt ham rasm, ham matn bilan kelgan bo\'lsa, ikkalasini solishtir, takrorlab qo\'shma; farq bo\'lsa hisobotda ayt.',
      '- Yangi Excelni JORIY papkaga (./) VAZIFA dagi nom bilan saqla.',
      '- Savol berib to\'xtama: bu avtomatik rejim, javob beradigan odam yo\'q. Taxmin bilan oxirigacha tayyorla, savollarni hisobotga yoz.',
      '- recalc.py va LibreOffice bu kompyuterda yo\'q: formulalarni va chegaralarni openpyxl bilan skriptda tekshir; rasmga chizib tekshira olmaganingni hisobotda ayt.',
      '- "present_files" o\'rniga: ish tugagach ./natija.json faylini yoz: {"fayl": "<yangi xlsx nomi>", "hisobot": "<FAQAT juda muhim narsalar>"}.',
      '- HISOBOT QOIDASI (VAZIFA 7-bo\'limdan USTUN): obyektlar ro\'yxati va jamini dastur o\'zi yozadi, sen ularni YOZMA. "hisobot" ga faqat juda muhim narsalarni yoz: obyekt qo\'shildi yoki chiqib ketdi, rasm o\'qilmadi yoki buzuq, varaqdagi jami bilan farq bor, aniq xato. Har biri bitta qisqa qator, o\'zbekcha lotin, jami 600 belgidan oshmasin. Muhim narsa bo\'lmasa "hisobot": "" yoz. Tekshiruv tafsilotlari, birlashtirishlar, taxminlar, LibreOffice haqida YOZMA.',
      '- natija.json ga "obyektlar" ham yoz — Excel dagi HAR BIR obyekt uchun bittadan: {"nom": "<Excel dagi obyekt nomi>", "manbalar": [...], "izoh": "..."}. Foydalanuvchi keyin botda obyekt raqamini yozsa, unga shu rasmlar va izoh yuboriladi.',
      '  - "manbalar": shu obyekt sonlari olingan rasm fayllarining joriy papkaga nisbatan yo\'li, papkadagi nomi bilan aynan (masalan "rasmlar/09_0913.jpg", ZIP ichidagisi "rasmlar/03_0846_zip/IMG_1.jpg"); yozma xabardan olingan bo\'lsa "matn HH:MM" (matnlar.txt dagi vaqt). Bir nechta bo\'lishi mumkin.',
      '  - "izoh": o\'zbekcha lotin, 800 belgigacha, odam tushunadigan qilib: qaysi varaq/xabar, varaqning qaysi ustuni yoki bo\'limidan olindi, har firma soni qayerdan keldi (masalan "AKBAYR STROY 23 = Акстрой 22 + комендант 1"), nimalar qo\'shildi, birlashtirildi yoki tashlab ketildi va nima uchun, varaqdagi jami bilan solishtirish.',
      '  - Obyekt ro\'yxatdagi nomi bilan (masalan "Проект Camp сервис (Саракулька)") yozilsin.',
      '- Agar ishni umuman bajarib bo\'lmasa: {"fayl": null, "hisobot": "<sababi>"} yoz.',
      '',
      vazifa,
    ].join('\n');

    const started = Date.now();
    const res = await runClaude(workDir, prompt);
    const mins = Math.round((Date.now() - started) / 60000);
    log(`Claude tugadi (kod ${res.code}, ${mins} daqiqa)`);

    const natija = readJson(path.join(workDir, 'natija.json'), null);
    if (!natija) {
      if (/not logged in|please run \/login/i.test(res.out)) throw new Error('Karl akkauntga kirmagan (Claude kaliti ishlamayapti). Kalitni yangilash kerak.');
      throw new Error(`Karl natija bermadi (kod ${res.code}).\n\n${res.out.trim().slice(-1500)}`);
    }
    const xlsx = natija.fayl ? path.join(workDir, path.basename(String(natija.fayl))) : null;
    if (!xlsx || !fs.existsSync(xlsx)) {
      await done(job.id, false, `❌ Excel tayyor bo'lmadi.\n\n${natija.hisobot || ''}`);
      return;
    }
    // Pardoz: qalin chetlar, qator orasida bo'sh joy, Итого qiymatlari faylga yoziladi
    const pz = spawnSync(`"${findPython()}" "${path.join(DIR, 'tozalash.py')}" "${xlsx}"`, { shell: true, encoding: 'utf8', env: { ...process.env, PYTHONIOENCODING: 'utf-8' } });
    log(`Pardoz: ${(pz.stdout || '').split('\n')[0].trim()} ${(pz.stderr || '').trim().slice(-500)}`);
    let royxat = '';
    let extra = null;
    const jl = (pz.stdout || '').split('\n').find((l) => l.startsWith('JSON:'));
    if (jl) {
      try {
        const objs = JSON.parse(jl.slice(5));
        const jami = objs.reduce((s, o) => s + o[1], 0);
        royxat = objs.map((o, i) => `${i + 1}. ${o[0]} — ${o[1]}`).join('\n') + `\n\nИТОГО: ${jami}`;
        // Har obyekt uchun manba rasmlari va izoh — botda raqam yozilganda ko'rsatiladi
        try { extra = buildDetails(workDir, objs, natija, got.sources); log(`Izohlar: ${extra.details.length} obyekt, ${extra.blobs.length} ta ZIP rasm`); }
        catch (e) { log(`Izohlarni tayyorlab bo'lmadi: ${e.message}`); }
      } catch {}
    }
    const muhim = String(natija.hisobot || '').trim();
    const xabar = `✅ Tabel tayyor (${day.uz})\n\n${royxat || muhim}${royxat && muhim ? `\n\n⚠️ ${muhim}` : ''}`;

    // Yangi fayl ertangi kun uchun asos bo'ladi; eskisini arxivga olamiz
    const arx = path.join(ASOS, 'eski');
    fs.mkdirSync(arx, { recursive: true });
    for (const f of fs.readdirSync(ASOS)) if (/\.xlsx$/i.test(f)) fs.renameSync(path.join(ASOS, f), path.join(arx, f));
    fs.copyFileSync(xlsx, path.join(ASOS, path.basename(xlsx)));

    await done(job.id, true, xabar, xlsx, extra);
    log(`Vazifa #${job.id} bajarildi: ${path.basename(xlsx)}`);
  } catch (e) {
    log(`Vazifa #${job.id} xato: ${e.message}`);
    await done(job.id, false, `❌ Tabelni tayyorlab bo'lmadi:\n${e.message}`);
  }
}

// ---------- Ishga tushirish ----------
async function main() {
  if (!config.bot_url || !config.tabel_key) { console.log('config.json da bot_url yoki tabel_key yo\'q.'); process.exit(1); }
  const r = spawnSync(`${CLAUDE} --version`, { shell: true, encoding: 'utf8' });
  if (r.status !== 0) { console.log('Claude Code topilmadi (claude-cli papkasi).'); process.exit(1); }
  log(`Claude: ${(r.stdout || '').trim()}`);
  fs.mkdirSync(ASOS, { recursive: true });
  fs.mkdirSync(ISH, { recursive: true });
  if (!latestBase()) log(`DIQQAT: asos papkasida Excel yo'q — oxirgi tabel faylini shu yerga qo'ying: ${ASOS}`);

  if (ONCE) {
    const { job } = await api('/tabel/poll');
    if (!job) { log('Navbatda vazifa yo\'q.'); return; }
    const b = await fetchBase();
    log(b ? `Asos: ${path.basename(b)}` : 'Botda asos Excel yo\'q.');
    await runJob(job);
    return;
  }

  log('Tayyor. Botda "🧾 Subchik tabel" tugmasini bosing. Bu oynani yopmang.');
  let lastErr = null;
  for (;;) {
    try {
      const { job } = await api('/tabel/poll');
      if (lastErr) log('Bot bilan aloqa tiklandi.');
      lastErr = null;
      if (job) await runJob(job);
    } catch (e) {
      if (e.message !== lastErr) log(`Bot bilan aloqa yo'q: ${e.message}`);
      lastErr = e.message;
    }
    await sleep(POLL_MS);
  }
}

process.on('unhandledRejection', (e) => log(`Xato: ${e && e.message ? e.message : e}`));
main().catch((e) => { console.error('Ishga tushmadi:', e.message); process.exit(1); });
