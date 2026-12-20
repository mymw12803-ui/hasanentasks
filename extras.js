// التصدير (PDF / Excel) + المساعد الصغير + منبه المهام
let ctx;           // { getStages, save, render, toast, esc }
let timer = null;
let greeted = false;

const OWNER = 'أستاذ حسنين';
const $ = id => document.getElementById(id);
const pad = n => String(n).padStart(2, '0');
const dayKey = (d = new Date()) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const clock = d => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const status = t => t.later ? 'مؤجلة' : t.done ? 'مكتملة' : 'متبقية';
const allTasks = () => ctx.getStages().flatMap(s => s.tasks.map(t => ({ stage: s, task: t })));
const alarmLabel = a => !a ? '' : a.daily ? `يومياً ${a.time}` : `${a.date} ${a.time}`;

// ==================== PDF ====================
// الطباعة من المتصفح هي الطريقة التي تحافظ على العربي سليماً داخل الـ PDF.
export function exportPDF() {
  if (!allTasks().length) return ctx.toast('لا توجد مهام للتصدير', '⚠️');
  const e = ctx.esc;
  const date = new Date().toLocaleDateString('ar-EG', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
  $('print-area').innerHTML = `<h1>تقرير مهام الأوبريشن والشحن — خيام</h1><p>${date}</p>` +
    ctx.getStages().map(s => `
      <h2>${e(s.badge)} — ${e(s.title)}</h2>
      <table>
        <thead><tr><th>#</th><th>المهمة</th><th>الأولوية</th><th>الحالة</th><th>المنبه</th></tr></thead>
        <tbody>${s.tasks.map((t, i) => `
          <tr>
            <td>${i + 1}</td>
            <td><b>${e(t.title)}</b><div>${e(t.desc)}</div></td>
            <td>${t.critical ? 'قصوى' : 'عادية'}</td>
            <td>${status(t)}</td>
            <td>${e(alarmLabel(t.alarm))}</td>
          </tr>`).join('')}
        </tbody>
      </table>`).join('');
  window.print();
}

// ==================== EXCEL ====================
function loadExcelJS() {
  if (window.ExcelJS) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
    s.onload = resolve;
    s.onerror = () => { s.remove(); reject(new Error('load failed')); };
    document.head.appendChild(s);
  });
}

export async function buildWorkbook() {
  await loadExcelJS();
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('المهام', {
    views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }],
    pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
  });
  ws.columns = [
    { header: 'المرحلة', width: 14 }, { header: 'اسم القسم', width: 32 }, { header: 'المهمة', width: 48 },
    { header: 'التفاصيل', width: 70 }, { header: 'التاج', width: 20 }, { header: 'الأولوية', width: 11 },
    { header: 'الحالة', width: 11 }, { header: 'المنبه', width: 20 }
  ];
  allTasks().forEach(({ stage, task }) => ws.addRow([stage.badge, stage.title, task.title, task.desc,
    task.tag, task.critical ? 'قصوى' : 'عادية', status(task), alarmLabel(task.alarm)]));
  const line = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  ws.eachRow((row, n) => row.eachCell({ includeEmpty: true }, cell => {
    cell.alignment = { vertical: 'top', horizontal: 'right', wrapText: true, readingOrder: 'rtl' };
    cell.border = { top: line, bottom: line, left: line, right: line };
    if (n === 1) {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF064E3B' } };
    }
  }));
  ws.autoFilter = 'A1:H1';
  return wb;
}

function download(data, name, type) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([data], { type }));
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

export async function exportExcel() {
  if (!allTasks().length) return ctx.toast('لا توجد مهام للتصدير', '⚠️');
  try {
    const wb = await buildWorkbook();
    download(await wb.xlsx.writeBuffer(), `khiam-tasks-${dayKey()}.xlsx`,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    ctx.toast('تم تحميل ملف Excel 📊');
  } catch (err) {
    console.error(err);
    ctx.toast('تعذر إنشاء ملف Excel، راجع الاتصال بالإنترنت', '⚠️');
  }
}

// ==================== ASSISTANT ====================
const GREETINGS = [
  'كيف حالك اليوم؟ نهارك سعيد 🌞',
  'صباح الفل! أتمنى لك يوماً خفيفاً ومنجزاً 🌷',
  'أهلاً بعودتك، يومك كله خير وبركة 🤲',
  'يا رب يكون يومك أحلى من أمس ✨',
  'نورت اللوحة! جاهزين ننجز سوا؟ 💪',
  'صباح النشاط، ابدأ باسم الله 🌿',
  'أسعد الله أوقاتك، لا تنس كوب القهوة ☕',
  'يوم جديد وفرصة جديدة، بالتوفيق 🚀',
  'طمني عليك، إن شاء الله مرتاح ومبسوط 😊',
  'أحلى تحية لأنشط واحد في الأوبريشن 👏'
];
const TIPS = [
  'ابدأ بالمهام ذات الأولوية القصوى وأنت في كامل تركيزك.',
  'الاتصال بالعميل دقيقة، لكنه يوفر عليك مرتجعاً كاملاً.',
  'اشرب ماء كل ساعة، التركيز يبدأ من الجسم.',
  'راجع العنوان مرتين قبل خروج الشحنة.',
  'ضع منبهاً للبيك أب قبل العصر حتى لا يفوتك.',
  'خذ استراحة 5 دقائق بعد كل ساعة عمل متواصلة.',
  'سجّل أي مشكلة فوراً ولا تعتمد على الذاكرة.',
  'حل المشكلة من جذرها أفضل من حلها كل يوم.',
  'صدّر نسخة احتياطية مرة في الأسبوع.',
  'قسّم المهمة الكبيرة إلى خطوات صغيرة تنجزها بسهولة.',
  'في آخر اليوم راجع المتبقي وأجّل ما لا يلزم اليوم.',
  'كلمة شكر للفريق ترفع الإنتاجية أكثر مما تتوقع.',
  'طابق الحسابات أولاً بأول حتى لا تتراكم.'
];
const dayNumber = () => Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000);
let tipOffset = 0;

function assistantText() {
  const open = allTasks().filter(x => !x.task.done && !x.task.later);
  const critical = open.filter(x => x.task.critical).length;
  $('bot-greeting').textContent = `مرحباً ${OWNER}، ${GREETINGS[dayNumber() % GREETINGS.length]}`;
  $('bot-summary').textContent = !allTasks().length ? 'اللوحة فارغة، ابدأ باستيراد المهام أو إضافة قسم.'
    : !open.length ? 'ما شاء الله، أنجزت كل مهام اليوم! 🎉'
    : `عندك ${open.length} مهمة متبقية، منها ${critical} حرجة.`;
  $('bot-tip').textContent = '💡 ' + TIPS[(dayNumber() + tipOffset) % TIPS.length];
}

function toggleBot(show) {
  if (show) assistantText();
  $('bot-bubble').hidden = !show;
}

// ==================== ALARMS ====================
const FIRED_KEY = 'khiam_alarms_fired';
const fired = () => { try { return JSON.parse(localStorage.getItem(FIRED_KEY)) || {}; } catch { return {}; } };
function markFired(id, stamp) {
  const all = fired();
  all[id] = stamp;
  localStorage.setItem(FIRED_KEY, JSON.stringify(all));
}
// The stamp identifies one occurrence: today's for daily alarms, the fixed date otherwise.
const stampOf = a => `${a.daily ? dayKey() : a.date} ${a.time}`;

export function dueAlarms(now = new Date()) {
  const current = `${dayKey(now)} ${clock(now)}`;
  const done = fired();
  return allTasks().filter(({ task }) => {
    const a = task.alarm;
    if (!a || task.done) return false;
    const stamp = stampOf(a);
    return stamp <= current && done[task.id] !== stamp;
  });
}

let audio;
function beep() {
  if (!audio) return;
  [0, 0.35, 0.7].forEach(at => {
    const o = audio.createOscillator(), g = audio.createGain();
    o.connect(g).connect(audio.destination);
    o.frequency.value = 880;
    g.gain.setValueAtTime(0.2, audio.currentTime + at);
    g.gain.exponentialRampToValueAtTime(0.001, audio.currentTime + at + 0.25);
    o.start(audio.currentTime + at);
    o.stop(audio.currentTime + at + 0.25);
  });
}

async function notify(task) {
  if (!('Notification' in window) || Notification.permission !== 'granted') return;
  const options = { body: task.title, tag: task.id, requireInteraction: true, dir: 'rtl', lang: 'ar' };
  try {
    const reg = await navigator.serviceWorker?.getRegistration();
    if (reg) await reg.showNotification('🔔 تذكير بمهمة', options);
    else new Notification('🔔 تذكير بمهمة', options);
  } catch (err) {
    console.warn(err);
  }
}

export function checkAlarms() {
  dueAlarms().forEach(({ task }) => {
    markFired(task.id, stampOf(task.alarm));
    const item = document.createElement('p');
    item.textContent = `${task.alarm.time} — ${task.title}`;
    $('ring-list').appendChild(item);
    $('ring-box').hidden = false;
    beep();
    notify(task);
  });
}

let editing = null;
function findTask() {
  return allTasks().find(x => x.task.id === editing)?.task;
}

export function openAlarm(taskId) {
  editing = taskId;
  const task = findTask();
  if (!task) return;
  $('alarm-title').textContent = task.title;
  $('alarm-time').value = task.alarm?.time || '';
  $('alarm-date').value = task.alarm?.date || dayKey();
  $('alarm-daily').checked = task.alarm ? task.alarm.daily : true;
  $('alarm-date').disabled = $('alarm-daily').checked;
  $('alarm-box').hidden = false;
}

function readAlarm() {
  const time = $('alarm-time').value;
  const daily = $('alarm-daily').checked;
  const date = daily ? '' : $('alarm-date').value;
  if (!time || (!daily && !date)) { ctx.toast('حدد وقت المنبه', '⚠️'); return null; }
  if (!daily && `${date} ${time}` <= `${dayKey()} ${clock(new Date())}`) {
    ctx.toast('هذا الموعد قد مضى', '⚠️');
    return null;
  }
  return { time, daily, date };
}

async function storeAlarm(alarm) {
  const task = findTask();
  if (!task) return;
  task.alarm = alarm;
  const all = fired();
  delete all[task.id];
  localStorage.setItem(FIRED_KEY, JSON.stringify(all));
  // A daily time that already passed today starts tomorrow.
  if (alarm?.daily && alarm.time <= clock(new Date())) markFired(task.id, stampOf(alarm));
  $('alarm-box').hidden = true;
  ctx.save();
  ctx.render();
  if (!alarm) return ctx.toast('تم إلغاء المنبه');
  ctx.toast(`تم ضبط المنبه 🔔 ${alarmLabel(alarm)}`);
  if ('Notification' in window && Notification.permission === 'default') await Notification.requestPermission();
  if ('Notification' in window && Notification.permission === 'denied') {
    ctx.toast('الإشعارات محظورة في المتصفح، سيظهر التنبيه داخل الموقع فقط', '⚠️');
  }
}

// ملف تقويم: يجعل الهاتف يرن حتى لو كان الموقع مغلقاً.
export function calendarFile(task, alarm) {
  const text = v => String(v || '').replace(/\\/g, '\\\\').replace(/\r?\n/g, '\\n').replace(/([,;])/g, '\\$1');
  const date = (alarm.daily ? dayKey() : alarm.date).replace(/-/g, '');
  const now = new Date().toISOString().replace(/[-:]|\.\d{3}/g, '');
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//khiam//tasks//AR', 'BEGIN:VEVENT',
    `UID:${task.id}@khiam-tasks`, `DTSTAMP:${now}`, `DTSTART:${date}T${alarm.time.replace(':', '')}00`,
    'DURATION:PT15M', alarm.daily ? 'RRULE:FREQ=DAILY' : null,
    `SUMMARY:${text(task.title)}`, `DESCRIPTION:${text(task.desc)}`,
    'BEGIN:VALARM', 'ACTION:DISPLAY', `DESCRIPTION:${text(task.title)}`, 'TRIGGER:PT0M', 'END:VALARM',
    'END:VEVENT', 'END:VCALENDAR'].filter(Boolean).join('\r\n');
}

// ==================== UI ====================
const UI = `
<style>
  #bot { position: fixed; bottom: 16px; left: 16px; z-index: 35; display: flex; flex-direction: column; align-items: flex-end; gap: 8px; }
  #bot-face { width: 58px; height: 58px; border-radius: 50%; background: #064e3b; font-size: 30px; cursor: pointer; box-shadow: 0 8px 20px #0004; animation: bob 2.5s ease-in-out infinite; }
  @keyframes bob { 50% { transform: translateY(-6px); } }
  #bot-bubble { width: min(300px, 80vw); background: #fff; border: 1px solid #e2e8f0; border-radius: 16px; padding: 14px; box-shadow: 0 10px 30px #0003; font-size: 13px; line-height: 1.8; }
  #bot [hidden], .pop[hidden] { display: none !important; }
  .pop { position: fixed; inset: 0; z-index: 55; display: flex; align-items: center; justify-content: center; background: #0f172a99; padding: 16px; }
  .pop > div { background: #fff; border-radius: 16px; padding: 20px; width: 100%; max-width: 380px; display: flex; flex-direction: column; gap: 10px; font-size: 14px; }
  .pop input:not([type=checkbox]) { border: 1px solid #e2e8f0; border-radius: 10px; padding: 8px; width: 100%; }
  .pop button, #bot-bubble button { border-radius: 10px; padding: 8px 14px; font-weight: 800; background: #f1f5f9; cursor: pointer; }
  .pop button.main { background: #064e3b; color: #fff; }
  #print-area { display: none; }
  @media print {
    body { background: #fff !important; }
    body > *:not(#print-area) { display: none !important; }
    #print-area { display: block; font-size: 11px; }
    #print-area h1 { font-size: 18px; font-weight: 900; }
    #print-area h2 { font-size: 13px; font-weight: 800; margin: 12px 0 4px; break-after: avoid; }
    #print-area table { width: 100%; border-collapse: collapse; }
    #print-area th, #print-area td { border: 1px solid #94a3b8; padding: 4px 6px; text-align: right; vertical-align: top; }
    #print-area th { background: #064e3b; color: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    #print-area tr { break-inside: avoid; }
  }
</style>
<div id="bot" hidden>
  <div id="bot-bubble" hidden>
    <b id="bot-greeting"></b>
    <p id="bot-summary"></p>
    <p id="bot-tip"></p>
    <button type="button" id="bot-more">نصيحة أخرى</button>
    <button type="button" id="bot-close">إغلاق</button>
  </div>
  <button type="button" id="bot-face" title="المساعد">🤖</button>
</div>
<div class="pop" id="alarm-box" hidden><div>
  <b>🔔 منبه المهمة</b>
  <p id="alarm-title"></p>
  <label>الوقت <input type="time" id="alarm-time"></label>
  <label><input type="checkbox" id="alarm-daily"> يتكرر كل يوم</label>
  <label>التاريخ (لمرة واحدة) <input type="date" id="alarm-date"></label>
  <button type="button" class="main" id="alarm-save">حفظ المنبه</button>
  <button type="button" id="alarm-calendar">📅 إضافة لتقويم الهاتف (يرن والموقع مغلق)</button>
  <button type="button" id="alarm-remove">إلغاء المنبه</button>
  <button type="button" id="alarm-close">رجوع</button>
</div></div>
<div class="pop" id="ring-box" hidden><div>
  <b>⏰ حان وقت المهمة</b>
  <div id="ring-list"></div>
  <button type="button" class="main" id="ring-ok">تمام</button>
</div></div>
<div id="print-area"></div>`;

export function initExtras(context) {
  ctx = context;
  document.body.insertAdjacentHTML('beforeend', UI);
  $('bot-face').onclick = () => toggleBot($('bot-bubble').hidden);
  $('bot-close').onclick = () => toggleBot(false);
  $('bot-more').onclick = () => { tipOffset++; assistantText(); };
  $('alarm-daily').onchange = () => { $('alarm-date').disabled = $('alarm-daily').checked; };
  $('alarm-save').onclick = () => { const a = readAlarm(); if (a) storeAlarm(a); };
  $('alarm-remove').onclick = () => storeAlarm(null);
  $('alarm-close').onclick = () => { $('alarm-box').hidden = true; };
  $('alarm-calendar').onclick = () => {
    const task = findTask(), a = readAlarm();
    if (!task || !a) return;
    download(calendarFile(task, a), 'task-reminder.ics', 'text/calendar;charset=utf-8');
    storeAlarm(a);
  };
  $('ring-ok').onclick = () => { $('ring-box').hidden = true; $('ring-list').innerHTML = ''; };
  // Browsers only allow sound after the user has interacted with the page.
  document.addEventListener('pointerdown', () => {
    audio ||= new (window.AudioContext || window.webkitAudioContext)();
    audio.resume();
  });
  document.addEventListener('visibilitychange', () => { if (timer && !document.hidden) checkAlarms(); });
  navigator.serviceWorker?.register('sw.js').catch(err => console.warn(err));
}

// Called every time the saved board arrives.
export function boardReady() {
  $('bot').hidden = false;
  if (!greeted) { greeted = true; toggleBot(true); }
  if (!timer) timer = setInterval(checkAlarms, 15000);
  checkAlarms();
}

export function boardClosed() {
  clearInterval(timer);
  timer = null;
  greeted = false;
  ['bot', 'bot-bubble', 'alarm-box', 'ring-box'].forEach(id => { $(id).hidden = true; });
  $('ring-list').innerHTML = '';
  $('print-area').innerHTML = '';
}
