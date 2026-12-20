import { initializeApp } from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js';
import { getAuth, onAuthStateChanged, signInWithEmailAndPassword, signOut, sendPasswordResetEmail,
  updatePassword, reauthenticateWithCredential, EmailAuthProvider } from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-auth.js';
import { getFirestore, doc, onSnapshot, setDoc } from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js';
import { firebaseConfig } from './config.js';
import { initExtras, boardReady, boardClosed, exportPDF, exportExcel, openAlarm } from './extras.js';

// ==================== STATE & STORAGE ====================
const configured = !firebaseConfig.apiKey.startsWith('PASTE');
const app = configured ? initializeApp(firebaseConfig) : null;
const auth = configured ? getAuth(app) : null;
const db = configured ? getFirestore(app) : null;

let stagesData = [];
let template = null;       // copy used by "restore defaults"
let boardRef = null;
let unsubscribe = null;
let loaded = false;        // never write before the saved board has arrived
let pending = false;
let activeFilter = 'all';
let searchQuery = '';

const $ = id => document.getElementById(id);

function setStatus(text) { $('sync-status').textContent = text; }

function saveState() {
  updateStats();
  if (!loaded) return;
  setDoc(boardRef, { stages: stagesData, template, updatedAt: Date.now() })
    .catch(e => {
      console.error(e);
      showToast('تعذر حفظ البيانات! راجع الاتصال أو الصلاحيات', '⚠️');
      setStatus('⚠️ لم يتم الحفظ');
    });
}

const cleanAlarm = a => a && /^\d\d:\d\d$/.test(a.time)
  && (a.daily || /^\d{4}-\d\d-\d\d$/.test(a.date))
  ? { time: a.time, daily: !!a.daily, date: a.daily ? '' : a.date } : null;

// Imported files are untrusted: keep ids and class names safe to place in HTML.
function cleanStages(list) {
  if (!Array.isArray(list) || !list.length || !list.every(s => s && Array.isArray(s.tasks))) return null;
  const safeId = v => String(v || 'id_' + Math.random().toString(36).slice(2)).replace(/[^\w-]/g, '_');
  return list.map(s => ({
    id: safeId(s.id),
    badge: String(s.badge || ''),
    title: String(s.title || ''),
    subtitle: String(s.subtitle || ''),
    colorClass: String(s.colorClass || '').replace(/[^\w -]/g, ''),
    collapsed: !!s.collapsed,
    isCustom: !!s.isCustom,
    tasks: s.tasks.map(t => ({
      id: safeId(t.id),
      title: String(t.title || ''),
      desc: String(t.desc || ''),
      tag: String(t.tag || ''),
      critical: !!t.critical,
      done: !!t.done,
      later: !!t.later,
      alarm: cleanAlarm(t.alarm)
    }))
  }));
}

// ==================== AUTH ====================
const AUTH_ERRORS = {
  'auth/invalid-credential': 'البريد أو كلمة السر غير صحيحة',
  'auth/wrong-password': 'كلمة السر غير صحيحة',
  'auth/too-many-requests': 'محاولات كثيرة، انتظر قليلاً ثم حاول',
  'auth/network-request-failed': 'لا يوجد اتصال بالإنترنت',
  'auth/weak-password': 'كلمة السر ضعيفة'
};
const authMessage = e => AUTH_ERRORS[e.code] || ('حدث خطأ: ' + e.code);

async function login(e) {
  e.preventDefault();
  if (!configured) return;
  $('login-error').textContent = '';
  $('login-btn').disabled = true;
  try {
    await signInWithEmailAndPassword(auth, $('login-email').value.trim(), $('login-password').value);
    $('login-password').value = '';
  } catch (err) {
    $('login-error').textContent = authMessage(err);
  }
  $('login-btn').disabled = false;
}

async function forgotPassword() {
  if (!configured) return;
  const email = $('login-email').value.trim();
  if (!email) { $('login-error').textContent = 'اكتب بريدك أولاً'; return; }
  try {
    await sendPasswordResetEmail(auth, email);
    showToast('إذا كان البريد مسجلاً فستصلك رسالة لتغيير كلمة السر');
  } catch (err) {
    $('login-error').textContent = authMessage(err);
  }
}

function logout() {
  if (pending) { showToast('انتظر حتى يكتمل الحفظ ثم اخرج', '⚠️'); return; }
  signOut(auth);
}

function openPasswordModal() {
  ['pass-current', 'pass-new', 'pass-confirm'].forEach(id => $(id).value = '');
  $('pass-error').textContent = '';
  $('password-modal').classList.replace('hidden', 'flex');
}

function closePasswordModal() {
  $('password-modal').classList.replace('flex', 'hidden');
}

async function savePasswordForm(e) {
  e.preventDefault();
  const next = $('pass-new').value;
  if (next !== $('pass-confirm').value) { $('pass-error').textContent = 'كلمتا السر غير متطابقتين'; return; }
  try {
    const user = auth.currentUser;
    await reauthenticateWithCredential(user, EmailAuthProvider.credential(user.email, $('pass-current').value));
    await updatePassword(user, next);
    closePasswordModal();
    showToast('تم تغيير كلمة السر 🔑');
  } catch (err) {
    $('pass-error').textContent = authMessage(err);
  }
}

function startBoard(user) {
  boardRef = doc(db, 'boards', user.uid);
  unsubscribe = onSnapshot(boardRef, { includeMetadataChanges: true }, snap => {
    // An empty answer from the local cache does not mean the account is empty.
    if (!snap.exists() && snap.metadata.fromCache) { setStatus('⏳ جاري التحميل…'); return; }
    pending = snap.metadata.hasPendingWrites;
    const data = snap.data() || {};
    stagesData = data.stages || [];
    template = data.template || null;
    loaded = true;
    setStatus(pending ? '⏳ جاري الحفظ…' : '☁️ تم الحفظ');
    renderStages();
    updateStats();
    boardReady();
  }, err => {
    console.error(err);
    showToast('لا توجد صلاحية لقراءة البيانات (راجع قواعد Firestore)', '⚠️');
  });
}

function stopBoard() {
  if (unsubscribe) unsubscribe();
  unsubscribe = null;
  loaded = false;
  pending = false;
  stagesData = [];
  template = null;
  boardClosed();
  $('stages-container').innerHTML = '';
  ['task-modal', 'stage-modal', 'confirm-modal', 'password-modal'].forEach(id => {
    $(id).classList.add('hidden');
    $(id).classList.remove('flex');
  });
}

// ==================== INITIALIZATION ====================
initExtras({ getStages: () => stagesData, save: saveState, render: renderStages, toast: showToast, esc: escapeHtml });
$('header-date').textContent = new Date().toLocaleDateString('ar-EG', {
  weekday: 'long', year: 'numeric', month: 'long', day: 'numeric'
});
window.addEventListener('beforeunload', e => { if (pending) e.preventDefault(); });

if (!configured) {
  $('login-error').textContent = 'لم يتم ضبط Firebase بعد: املأ ملف config.js';
} else {
  onAuthStateChanged(auth, user => {
    stopBoard();
    $('login-screen').classList.toggle('hidden', !!user);
    $('login-screen').classList.toggle('flex', !user);
    if (user) startBoard(user);
  });
}

    // ==================== RENDER ENGINE ====================
    function renderStages() {
      const container = document.getElementById('stages-container');
      container.innerHTML = '';

      let totalVisibleTasks = 0;

      stagesData.forEach((stage, stageIndex) => {
        const filteredTasks = stage.tasks.filter(task => {
          // Filter chip check
          if (activeFilter === 'later' ? !task.later : task.later) return false;
          if (activeFilter === 'pending' && task.done) return false;
          if (activeFilter === 'done' && !task.done) return false;
          if (activeFilter === 'critical' && !task.critical) return false;

          // Search query check
          if (searchQuery.trim() !== '') {
            const q = searchQuery.trim().toLowerCase();
            const matchTitle = task.title.toLowerCase().includes(q);
            const matchDesc = (task.desc || '').toLowerCase().includes(q);
            const matchTag = (task.tag || '').toLowerCase().includes(q);
            if (!matchTitle && !matchDesc && !matchTag) return false;
          }
          return true;
        });

        // Hide empty stages when searching or filtering (except 'all')
        if (filteredTasks.length === 0 && (searchQuery.trim() !== '' || activeFilter !== 'all')) {
          return;
        }

        totalVisibleTasks += filteredTasks.length;

        const active = stage.tasks.filter(t => !t.later);
        const stageTotal = active.length;
        const stageDone = active.filter(t => t.done).length;
        const isAllStageDone = stageTotal > 0 && stageDone === stageTotal;

        const stageCard = document.createElement('section');
        stageCard.className = 'bg-white rounded-2xl border border-slate-200 shadow-2xs overflow-hidden';

        stageCard.innerHTML = `
          <!-- Stage Header -->
          <div class="p-4 sm:px-6 sm:py-4 bg-slate-50/90 border-b border-slate-200/80 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div class="flex items-start gap-3 cursor-pointer flex-1" onclick="toggleStageCollapse('${stage.id}')">
              <button type="button" class="mt-0.5 w-7 h-7 rounded-lg bg-white border border-slate-200 text-slate-600 flex items-center justify-center text-xs font-black shrink-0 shadow-2xs">
                ${stage.collapsed ? '◀' : '▼'}
              </button>
              <div>
                <div class="flex flex-wrap items-center gap-2 mb-1">
                  <span class="px-2.5 py-0.5 rounded-lg text-xs font-black ${stage.colorClass || 'bg-emerald-100 text-emerald-900'}">
                    ${escapeHtml(stage.badge || `المرحلة ${stageIndex + 1}`)}
                  </span>
                  <h2 class="text-base sm:text-lg font-black text-slate-800">${escapeHtml(stage.title)}</h2>
                </div>
                ${stage.subtitle ? `<p class="text-xs text-slate-500 font-medium">${escapeHtml(stage.subtitle)}</p>` : ''}
              </div>
            </div>

            <div class="flex items-center justify-between sm:justify-end gap-2 shrink-0 border-t sm:border-t-0 pt-2.5 sm:pt-0 border-slate-200/60">
              <span class="text-xs font-extrabold px-3 py-1 rounded-xl ${isAllStageDone ? 'bg-emerald-100 text-brand-emerald' : 'bg-slate-200/80 text-slate-700'}">
                ${stageDone} / ${stageTotal} مكتمل
              </span>
              <button
                type="button"
                onclick="openAddTaskModal('${stage.id}')"
                title="إضافة مهمة داخل هذا القسم"
                class="px-3 py-1.5 rounded-xl bg-brand-emeraldSoft hover:bg-emerald-100 text-brand-emerald text-xs font-extrabold transition cursor-pointer"
              >
                + مهمة هنا
              </button>
              ${stage.isCustom ? `
                <button
                  type="button"
                  onclick="confirmDeleteStage('${stage.id}')"
                  title="حذف هذا القسم"
                  class="p-1.5 rounded-xl text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                >🗑️</button>
              ` : ''}
            </div>
          </div>

          <!-- Stage Tasks List -->
          <div class="stage-body divide-y divide-slate-100 ${stage.collapsed ? 'hidden' : ''}">
            ${filteredTasks.length === 0 ? `
              <div class="p-6 text-center text-xs text-slate-400 font-semibold">
                لا توجد مهام في هذا القسم حالياً. اضغط على "+ مهمة هنا" لإضافة مهمة.
              </div>
            ` : filteredTasks.map((task, idx) => `
              <div class="group flex items-start gap-3.5 p-4 sm:px-6 hover:bg-slate-50/80 transition ${task.done ? 'bg-slate-50/40' : ''}">
                <input
                  type="checkbox"
                  id="chk_${task.id}"
                  ${task.done ? 'checked' : ''}
                  onchange="toggleTaskDone('${stage.id}', '${task.id}')"
                  class="task-checkbox mt-1 w-5 h-5 rounded-lg border-slate-300 text-brand-emerald focus:ring-brand-emerald cursor-pointer shrink-0 accent-emerald-800"
                />

                <label for="chk_${task.id}" class="task-body flex-1 cursor-pointer select-none">
                  <div class="flex flex-wrap items-center gap-2 mb-1">
                    <span class="task-title text-sm sm:text-[15px] font-extrabold text-slate-800 transition leading-snug">
                      ${escapeHtml(task.title)}
                    </span>
                    ${task.critical ? `
                      <span class="px-2 py-0.5 rounded-md bg-amber-100 text-amber-900 text-[11px] font-extrabold border border-amber-200/80">
                        🔥 أولوية قصوى
                      </span>
                    ` : ''}
                    ${task.alarm ? `<span class="px-2 py-0.5 rounded-md bg-sky-100 text-sky-900 text-[11px] font-bold">🔔 ${task.alarm.daily ? 'يومياً' : escapeHtml(task.alarm.date)} ${escapeHtml(task.alarm.time)}</span>` : ''}
                    ${task.tag ? `
                      <span class="px-2 py-0.5 rounded-md bg-slate-100 text-slate-600 text-[11px] font-bold">
                        #${escapeHtml(task.tag)}
                      </span>
                    ` : ''}
                  </div>
                  ${task.desc ? `
                    <p class="task-desc text-xs sm:text-sm text-slate-600 leading-relaxed transition">
                      ${escapeHtml(task.desc)}
                    </p>
                  ` : ''}
                </label>

                <!-- Inline Edit & Delete Actions -->
                <div class="flex items-center gap-1 shrink-0 opacity-90 sm:opacity-40 group-hover:opacity-100 transition">
                  <button
                    type="button"
                    onclick="openAlarm('${task.id}')"
                    title="منبه المهمة"
                    class="p-2 rounded-xl hover:bg-sky-50 transition cursor-pointer text-xs font-bold"
                  >🔔</button>
                  <button
                    type="button"
                    onclick="toggleTaskLater('${stage.id}', '${task.id}')"
                    title="${task.later ? 'إرجاعها لمهام اليوم' : 'تأجيلها لوقت لاحق'}"
                    class="p-2 rounded-xl hover:bg-amber-50 transition cursor-pointer text-xs font-bold"
                  >${task.later ? '↩️' : '📥'}</button>
                  <button
                    type="button"
                    onclick="openEditTaskModal('${stage.id}', '${task.id}')"
                    title="تعديل المهمة"
                    class="p-2 rounded-xl text-slate-500 hover:text-indigo-700 hover:bg-indigo-50 transition cursor-pointer text-xs font-bold"
                  >
                    ✏️
                  </button>
                  <button
                    type="button"
                    onclick="confirmDeleteTask('${stage.id}', '${task.id}')"
                    title="حذف المهمة"
                    class="p-2 rounded-xl text-slate-500 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer text-xs font-bold"
                  >
                    🗑️
                  </button>
                </div>
              </div>
            `).join('')}
          </div>
        `;

        container.appendChild(stageCard);
      });

      if (!stagesData.length) {
        container.innerHTML = `
          <div class="bg-white rounded-2xl p-10 text-center border border-slate-200 space-y-2">
            <div class="text-3xl">📂</div>
            <p class="text-sm font-extrabold text-slate-700">اللوحة فارغة. اضغط "استيراد" واختر ملف المهام، أو أضف "قسم جديد".</p>
          </div>`;
      } else if (totalVisibleTasks === 0 && (searchQuery.trim() !== '' || activeFilter !== 'all')) {
        container.innerHTML = `
          <div class="bg-white rounded-2xl p-10 text-center border border-slate-200 space-y-2">
            <div class="text-3xl">🔎</div>
            <p class="text-sm font-extrabold text-slate-700">لا توجد مهام مطابقة لبحثك أو الفلتر الحالي</p>
            <button onclick="resetFilters()" class="mt-2 px-4 py-2 rounded-xl bg-brand-emerald text-white text-xs font-bold cursor-pointer">
              عرض جميع المهام
            </button>
          </div>
        `;
      }
    }

    function updateStats() {
      let total = 0;
      let done = 0;
      let criticalRemaining = 0;

      stagesData.forEach(s => {
        s.tasks.forEach(t => {
          if (t.later) return;
          total++;
          if (t.done) {
            done++;
          } else if (t.critical) {
            criticalRemaining++;
          }
        });
      });

      const pct = total === 0 ? 0 : Math.round((done / total) * 100);
      document.getElementById('progress-stats').textContent = `${done} من ${total} مهمة مكتملة`;
      document.getElementById('progress-percent').textContent = `${pct}%`;
      document.getElementById('progress-bar').style.width = `${pct}%`;

      const critEl = document.getElementById('critical-stats');
      if (criticalRemaining > 0) {
        critEl.textContent = `🔥 متبقي ${criticalRemaining} مهام حرجة`;
      } else {
        critEl.textContent = `✨ كل المهام الحرجة مكتملة`;
      }
    }

    // ==================== TASK INTERACTIONS ====================
    function toggleTaskDone(stageId, taskId) {
      const stage = stagesData.find(s => s.id === stageId);
      if (!stage) return;
      const task = stage.tasks.find(t => t.id === taskId);
      if (!task) return;
      task.done = !task.done;
      if (task.done) task.later = false;
      saveState();
      renderStages();
    }

    function toggleTaskLater(stageId, taskId) {
      const task = stagesData.find(s => s.id === stageId)?.tasks.find(t => t.id === taskId);
      if (!task) return;
      task.later = !task.later;
      saveState();
      renderStages();
      showToast(task.later ? 'تم تأجيل المهمة، تجدها في "مؤجلة" 📥' : 'رجعت المهمة لمهام اليوم ↩️');
    }

    function toggleStageCollapse(stageId) {
      const stage = stagesData.find(s => s.id === stageId);
      if (!stage) return;
      stage.collapsed = !stage.collapsed;
      saveState();
      renderStages();
    }

    function toggleAllStages(expand) {
      stagesData.forEach(s => {
        s.collapsed = !expand;
      });
      saveState();
      renderStages();
    }

    function setFilter(filter) {
      activeFilter = filter;
      document.querySelectorAll('.filter-chip').forEach(btn => {
        btn.className = 'filter-chip px-3 py-1.5 rounded-xl text-xs font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 cursor-pointer transition';
      });
      const activeBtn = document.getElementById(`chip-${filter}`);
      if (filter === 'critical') {
        activeBtn.className = 'filter-chip px-3 py-1.5 rounded-xl text-xs font-extrabold bg-amber-500 text-slate-950 cursor-pointer transition shadow-2xs';
      } else {
        activeBtn.className = 'filter-chip px-3 py-1.5 rounded-xl text-xs font-extrabold bg-brand-emerald text-white cursor-pointer transition shadow-2xs';
      }
      renderStages();
    }

    function handleSearch(val) {
      searchQuery = val;
      renderStages();
    }

    function resetFilters() {
      searchQuery = '';
      document.getElementById('search-input').value = '';
      setFilter('all');
    }

    // ==================== ADD / EDIT / DELETE MODALS ====================
    function populateStageSelect(selectedStageId) {
      const select = document.getElementById('task-stage-select');
      select.innerHTML = stagesData.map((s, idx) => `
        <option value="${s.id}" ${s.id === selectedStageId ? 'selected' : ''}>
          ${escapeHtml(s.badge || `قسم ${idx + 1}`)} — ${escapeHtml(s.title)}
        </option>
      `).join('');
    }

    function openAddTaskModal(preselectedStageId = null) {
      if (!stagesData.length) { showToast('أضف قسماً أولاً 📂', '⚠️'); return; }
      document.getElementById('task-modal-heading').innerHTML = '<span>➕</span><span>إضافة مهمة جديدة</span>';
      document.getElementById('edit-task-id').value = '';
      document.getElementById('edit-old-stage-id').value = '';
      document.getElementById('task-title-input').value = '';
      document.getElementById('task-desc-input').value = '';
      document.getElementById('task-tag-input').value = '';
      document.getElementById('task-priority-input').checked = false;

      populateStageSelect(preselectedStageId || stagesData[0]?.id);
      const modal = document.getElementById('task-modal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
      setTimeout(() => document.getElementById('task-title-input').focus(), 50);
    }

    function openEditTaskModal(stageId, taskId) {
      const stage = stagesData.find(s => s.id === stageId);
      const task = stage?.tasks.find(t => t.id === taskId);
      if (!task) return;

      document.getElementById('task-modal-heading').innerHTML = '<span>✏️</span><span>تعديل المهمة</span>';
      document.getElementById('edit-task-id').value = task.id;
      document.getElementById('edit-old-stage-id').value = stageId;
      document.getElementById('task-title-input').value = task.title;
      document.getElementById('task-desc-input').value = task.desc || '';
      document.getElementById('task-tag-input').value = task.tag || '';
      document.getElementById('task-priority-input').checked = !!task.critical;

      populateStageSelect(stageId);
      const modal = document.getElementById('task-modal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeTaskModal() {
      const modal = document.getElementById('task-modal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    function saveTaskForm(e) {
      e.preventDefault();
      const editId = document.getElementById('edit-task-id').value;
      const oldStageId = document.getElementById('edit-old-stage-id').value;
      const targetStageId = document.getElementById('task-stage-select').value;
      const title = document.getElementById('task-title-input').value.trim();
      const desc = document.getElementById('task-desc-input').value.trim();
      const tag = document.getElementById('task-tag-input').value.trim();
      const critical = document.getElementById('task-priority-input').checked;

      if (!title) return;

      const targetStage = stagesData.find(s => s.id === targetStageId);
      if (!targetStage) return;

      if (editId) {
        // Editing existing task
        const oldStage = stagesData.find(s => s.id === oldStageId);
        const taskIdx = oldStage ? oldStage.tasks.findIndex(t => t.id === editId) : -1;
        if (taskIdx !== -1) {
          const existingTask = oldStage.tasks[taskIdx];
          const updatedTask = {
            ...existingTask,
            title,
            desc,
            tag,
            critical
          };
          if (oldStageId === targetStageId) {
            oldStage.tasks[taskIdx] = updatedTask;
          } else {
            oldStage.tasks.splice(taskIdx, 1);
            targetStage.tasks.push(updatedTask);
          }
        }
        showToast('تم تعديل المهمة بنجاح ✏️');
      } else {
        // Adding new task
        targetStage.collapsed = false;
        targetStage.tasks.push({
          id: 'custom_' + Date.now(),
          title,
          desc,
          tag,
          critical,
          done: false
        });
        showToast('تمت إضافة المهمة الجديدة ✅');
      }

      saveState();
      renderStages();
      closeTaskModal();
    }

    function confirmDeleteTask(stageId, taskId) {
      openConfirmDialog(
        'حذف المهمة',
        'هل أنت متأكد من حذف هذه المهمة نهائياً من القائمة؟',
        () => {
          const stage = stagesData.find(s => s.id === stageId);
          if (!stage) return;
          stage.tasks = stage.tasks.filter(t => t.id !== taskId);
          saveState();
          renderStages();
          showToast('تم حذف المهمة 🗑️');
        }
      );
    }

    // ==================== ADD / DELETE STAGE ====================
    function openAddStageModal() {
      document.getElementById('new-stage-title').value = '';
      document.getElementById('new-stage-subtitle').value = '';
      const modal = document.getElementById('stage-modal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
      setTimeout(() => document.getElementById('new-stage-title').focus(), 50);
    }

    function closeStageModal() {
      const modal = document.getElementById('stage-modal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    function saveStageForm(e) {
      e.preventDefault();
      const title = document.getElementById('new-stage-title').value.trim();
      const subtitle = document.getElementById('new-stage-subtitle').value.trim();
      if (!title) return;

      const nextNum = stagesData.length + 1;
      stagesData.push({
        id: 'stage_custom_' + Date.now(),
        badge: `المرحلة ${nextNum}`,
        title,
        subtitle,
        colorClass: 'bg-teal-100 text-teal-900',
        collapsed: false,
        isCustom: true,
        tasks: []
      });

      saveState();
      renderStages();
      closeStageModal();
      showToast('تمت إضافة القسم الجديد 📂');
    }

    function confirmDeleteStage(stageId) {
      openConfirmDialog(
        'حذف القسم بالكامل',
        'سيتم حذف هذا القسم وجميع المهام الموجودة بداخله. هل تريد المتابعة؟',
        () => {
          stagesData = stagesData.filter(s => s.id !== stageId);
          saveState();
          renderStages();
          showToast('تم حذف القسم');
        }
      );
    }

    // ==================== DAILY RESET & BACKUP ====================
    function confirmDailyReset() {
      openConfirmDialog(
        'تصفير إنجاز اليوم (بدء يوم جديد)',
        'سيتم إزالة علامات الإنجاز عن جميع المهام لبدء يوم عمل جديد، مع الإبقاء على كل المهام والأقسام التي أضفتها أو عدلتها.',
        () => {
          stagesData.forEach(s => {
            s.tasks.forEach(t => {
              t.done = false;
            });
          });
          saveState();
          renderStages();
          showToast('تم تصفير إنجاز اليوم بنجاح 🔄');
        }
      );
    }

    function confirmRestoreDefaultTemplate() {
      if (!template) { showToast('لا توجد قائمة أصلية محفوظة بعد', '⚠️'); return; }
      openConfirmDialog(
        'استعادة القائمة الافتراضية الأصلية',
        'تحذير: سيتم مسح أي مهام مخصصة أضفتها وإرجاع الدليل لحالته الأصلية الأولى. هل أنت متأكد؟',
        () => {
          stagesData = JSON.parse(JSON.stringify(template));
          saveState();
          renderStages();
          showToast('تمت استعادة القائمة الافتراضية');
        }
      );
    }

    function exportBackupJSON() {
      const dataStr = JSON.stringify(stagesData, null, 2);
      const blob = new Blob([dataStr], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const dateStamp = new Date().toISOString().slice(0, 10);
      a.href = url;
      a.download = `khiam-operations-tasks-${dateStamp}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      showToast('تم تحميل ملف النسخة الاحتياطية ⬇️');
    }

    function importBackupJSON(event) {
      const file = event.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const imported = cleanStages(JSON.parse(e.target.result));
          if (!imported) {
            showToast('صيغة الملف غير صحيحة', '⚠️');
          } else if (!loaded) {
            showToast('انتظر تحميل البيانات أولاً', '⚠️');
          } else {
            const apply = () => {
              stagesData = imported;
              if (!template) template = JSON.parse(JSON.stringify(imported));
              saveState();
              renderStages();
              showToast('تم استيراد المهام بنجاح ⬆️');
            };
            if (stagesData.length) openConfirmDialog('استيراد نسخة', 'سيتم استبدال كل المهام الحالية بمحتوى الملف. هل تريد المتابعة؟', apply);
            else apply();
          }
        } catch (err) {
          showToast('خطأ في قراءة الملف', '⚠️');
        }
        event.target.value = '';
      };
      reader.readAsText(file);
    }

    // ==================== CLIPBOARD HELPERS ====================
    function copyAddressPrompt() {
      const text = document.getElementById('address-prompt-text').textContent.trim();
      copyToClipboard(text, 'تم نسخ أمر تظبيط العناوين جاهز للصق في ChatGPT / Gemini 📋');
    }

    function copyWhatsAppReport() {
      const dateStr = new Date().toLocaleDateString('ar-EG', { weekday: 'long', day: 'numeric', month: 'long' });
      let text = `*📋 تقرير مهام الأوبريشن والشحن اليومية — خيام*\n`;
      text += `📅 ${dateStr}\n\n`;

      stagesData.forEach(stage => {
        const doneCount = stage.tasks.filter(t => t.done && !t.later).length;
        text += `*🔹 ${stage.title}* (${doneCount}/${stage.tasks.filter(t => !t.later).length})\n`;
        stage.tasks.forEach(t => {
          const icon = t.later ? '📥' : t.done ? '✅' : '▫️';
          text += `${icon} ${t.title}\n`;
        });
        text += `\n`;
      });

      copyToClipboard(text, 'تم نسخ ملخص المهام جاهز للإرسال على واتساب 📋');
    }

    function copyToClipboard(text, successMsg) {
      const textarea = document.createElement('textarea');
      textarea.value = text;
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      try {
        document.execCommand('copy');
        showToast(successMsg);
      } catch (e) {
        showToast('تعذر النسخ التلقائي', '⚠️');
      }
      document.body.removeChild(textarea);
    }

    // ==================== UI UTILITIES ====================
    function showToast(msg, icon = '✅') {
      const toast = document.getElementById('toast');
      document.getElementById('toast-msg').textContent = msg;
      document.getElementById('toast-icon').textContent = icon;
      toast.classList.remove('hidden');
      toast.classList.add('flex');
      clearTimeout(window._toastTimer);
      window._toastTimer = setTimeout(() => {
        toast.classList.add('hidden');
        toast.classList.remove('flex');
      }, 3000);
    }

    function openConfirmDialog(title, body, onConfirm) {
      const modal = document.getElementById('confirm-modal');
      document.getElementById('confirm-title').textContent = title;
      document.getElementById('confirm-body').textContent = body;
      modal.classList.remove('hidden');
      modal.classList.add('flex');

      const cancelBtn = document.getElementById('confirm-cancel');
      const okBtn = document.getElementById('confirm-ok');

      const close = () => {
        modal.classList.add('hidden');
        modal.classList.remove('flex');
      };

      cancelBtn.onclick = close;
      okBtn.onclick = () => {
        close();
        onConfirm();
      };
    }

    function escapeHtml(str) {
      return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }

// Functions used by the inline handlers in the HTML
Object.assign(window, {
  closePasswordModal,
  closeStageModal,
  closeTaskModal,
  confirmDailyReset,
  confirmDeleteStage,
  confirmDeleteTask,
  exportExcel,
  exportPDF,
  openAlarm,
  confirmRestoreDefaultTemplate,
  copyAddressPrompt,
  copyWhatsAppReport,
  exportBackupJSON,
  forgotPassword,
  handleSearch,
  importBackupJSON,
  login,
  logout,
  openAddStageModal,
  openAddTaskModal,
  openEditTaskModal,
  openPasswordModal,
  resetFilters,
  savePasswordForm,
  saveStageForm,
  saveTaskForm,
  setFilter,
  toggleAllStages,
  toggleStageCollapse,
  toggleTaskDone,
  toggleTaskLater
});
