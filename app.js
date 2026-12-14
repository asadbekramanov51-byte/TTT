/**
 * TTT — Dynamic N-Group Interactive Card Scoring App
 * - Automatically displays as many groups as sheets exist in E:\test\talabalar royxati.xlsx (2, 3, 4, ..., N)
 * - Supports unlimited (N) students per group
 * - Works locally via TTT_ochish.bat AND via GitHub Pages (connected to local Excel or Google Sheets)
 */

// Optional: Google Sheets Web App URL (leave empty to use E:\test\talabalar royxati.xlsx on your PC)
const GOOGLE_SCRIPT_URL = '';

const LOCAL_API_URL = 'http://localhost:8765/api/data';
const USE_GOOGLE_SHEETS = Boolean(GOOGLE_SCRIPT_URL && GOOGLE_SCRIPT_URL.trim());

// Dynamic groups list: [ { name: 'ATT 241 guruh', students: [...] }, ... ]
let groupsList = [];
let activeGroup = null;
let flippedCards = new Set();
let isSyncing = false;

// DOM Elements
const homeScreen = document.getElementById('home-screen');
const groupScreen = document.getElementById('group-screen');
const groupButtonsGrid = document.getElementById('group-buttons-grid');
const groupSwitcher = document.getElementById('group-switcher');
const cardsGrid = document.getElementById('cards-grid');
const activeGroupTitle = document.getElementById('active-group-title');

const statCount = document.getElementById('stat-count');
const statTotalScore = document.getElementById('stat-total-score');
const statDone = document.getElementById('stat-done');
const statUndone = document.getElementById('stat-undone');

// Modal Elements
const studentModal = document.getElementById('student-modal');
const modalTitle = document.getElementById('modal-title');
const studentForm = document.getElementById('student-form');
const studentEditId = document.getElementById('student-edit-id');
const studentNameInput = document.getElementById('student-name-input');

// ==================== HELPERS ====================
function getActiveGroupObj() {
  return groupsList.find((g) => g.name === activeGroup) || null;
}

function getActiveStudents() {
  const g = getActiveGroupObj();
  return g ? g.students : [];
}

function toArray(val) {
  if (Array.isArray(val)) return val;
  return val ? [val] : [];
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatScore(val) {
  const n = Number(val) || 0;
  return n > 0 ? `+${n}` : String(n);
}

// ==================== LIVE SYNC ====================
async function loadFromExcelServer(silent = true) {
  if (isSyncing) return;
  const endpoint = USE_GOOGLE_SHEETS
    ? `${GOOGLE_SCRIPT_URL}${GOOGLE_SCRIPT_URL.includes('?') ? '&' : '?'}t=${Date.now()}`
    : `${LOCAL_API_URL}?t=${Date.now()}`;

  try {
    const res = await fetch(endpoint, { cache: 'no-store' });
    if (!res.ok) throw new Error('Server javob bermadi');
    const data = await res.json();

    // Support both { groups: [{ name, students }] } and legacy { "Sheet1": [...] }
    if (data && data.groups !== undefined) {
      groupsList = toArray(data.groups).map((g) => ({
        name: String(g.name || '').trim() || 'Guruh',
        students: toArray(g.students).map((s) => ({
          id: s.id,
          name: String(s.name || '').trim(),
          score: Number(s.score) || 0,
          done: Number(s.done) || 0,
          undone: Number(s.undone) || 0,
          picked: Number(s.picked) || ((Number(s.done) || 0) + (Number(s.undone) || 0))
        }))
      }));
    } else if (data && typeof data === 'object') {
      groupsList = Object.keys(data).map((sheetName) => ({
        name: sheetName,
        students: toArray(data[sheetName]).map((s) => ({
          id: s.id,
          name: String(s.name || '').trim(),
          score: Number(s.score) || 0,
          done: Number(s.done) || 0,
          undone: Number(s.undone) || 0,
          picked: Number(s.picked) || ((Number(s.done) || 0) + (Number(s.undone) || 0))
        }))
      }));
    }

    // Keep only flipped card IDs that still exist
    const validIds = new Set();
    groupsList.forEach((g) => g.students.forEach((s) => validIds.add(s.id)));
    for (const id of Array.from(flippedCards)) {
      if (!validIds.has(id)) flippedCards.delete(id);
    }

    // If active group was deleted in Excel, return home
    if (activeGroup && !groupsList.some((g) => g.name === activeGroup)) {
      goHome();
    }

    renderHomeGroups();
    renderGroupSwitcher();
    if (activeGroup) renderCards();
    if (!silent) showToast('Excel bazadan yuklandi!', 'success');
  } catch (err) {
    console.error('Bazani o‘qishda xatolik:', err);
    renderHomeGroups();
    if (!silent) showToast('Kompyuterdagi Excel server ishlamayapti (TTT_ochish.bat ni yoqing).', 'error');
  }
}

async function saveState() {
  renderHomeGroups();
  isSyncing = true;
  try {
    const payload = { groups: groupsList };
    const targetUrl = USE_GOOGLE_SHEETS ? GOOGLE_SCRIPT_URL : LOCAL_API_URL;
    const res = await fetch(targetUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    if (res.status === 423) {
      showToast('Excel fayl ochiq turibdi! O‘zgarish saqlanishi uchun Excel dasturini yoping.', 'error');
    }
  } catch (err) {
    console.error('Saqlashda xatolik:', err);
    showToast('Excelga saqlab bo‘lmadi (TTT_ochish.bat yoqilganini tekshiring).', 'error');
  } finally {
    isSyncing = false;
  }
}

function exportExcelFile() {
  try {
    const workbookObj = {};
    groupsList.forEach((g) => {
      workbookObj[g.name] = g.students;
    });
    const xlsxBytes = XlsxEngine.writeWorkbook(workbookObj);
    const blob = new Blob([xlsxBytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'talabalar royxati.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
    showToast('talabalar royxati.xlsx yuklab olindi!', 'success');
  } catch (err) {
    console.error(err);
    showToast('Excel yaratishda xatolik: ' + err.message, 'error');
  }
}

window.addEventListener('focus', () => {
  loadFromExcelServer(true);
});

// ==================== DYNAMIC GROUP BUTTONS & SWITCHER ====================
function renderHomeGroups() {
  if (!groupButtonsGrid) return;

  if (groupsList.length === 0) {
    groupButtonsGrid.innerHTML = `
      <div class="empty-state">
        <h3>Guruhlar yuklanmadi</h3>
        <p style="margin-top:8px;"><strong>TTT_ochish.bat</strong> orqali oching va <strong>E:\\test\\talabalar royxati.xlsx</strong> da guruhlar (varaqlar) borligini tekshiring.</p>
      </div>
    `;
    return;
  }

  groupButtonsGrid.innerHTML = groupsList
    .map((g, idx) => {
      const themeNum = (idx % 4) + 1;
      const total = g.students.reduce((acc, s) => acc + (Number(s.score) || 0), 0);
      const delay = Math.min(idx * 0.08, 0.4);
      return `
        <button class="group-hero-btn group-btn-${themeNum}" data-group="${escapeHtml(g.name)}" style="animation-delay:${delay}s">
          <div class="btn-glow"></div>
          <div class="btn-content">
            <div class="group-icon">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8">
                <path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/>
                <circle cx="9" cy="7" r="4"/>
                <path d="M23 21v-2a4 4 0 0 0-3-3.87"/>
                <path d="M16 3.13a4 4 0 0 1 0 7.75"/>
              </svg>
            </div>
            <div class="group-label-wrap">
              <span class="group-tag">${idx + 1}-GURUH</span>
              <h2 class="group-name">${escapeHtml(g.name)}</h2>
            </div>
            <div class="group-meta">
              <span class="meta-chip">${g.students.length} talaba</span>
              <span class="meta-chip score-chip">Jami: ${formatScore(total)} ball</span>
            </div>
            <div class="group-arrow">
              <span>Kirish</span>
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/></svg>
            </div>
          </div>
        </button>
      `;
    })
    .join('');
}

function renderGroupSwitcher() {
  if (!groupSwitcher) return;
  groupSwitcher.innerHTML = groupsList
    .map((g) => `
      <button class="switch-tab ${g.name === activeGroup ? 'active' : ''}" data-group="${escapeHtml(g.name)}">
        ${escapeHtml(g.name)}
      </button>
    `)
    .join('');
}

groupButtonsGrid.addEventListener('click', (e) => {
  const btn = e.target.closest('.group-hero-btn');
  if (!btn) return;
  openGroup(btn.dataset.group);
});

groupSwitcher.addEventListener('click', (e) => {
  const tab = e.target.closest('.switch-tab');
  if (!tab) return;
  openGroup(tab.dataset.group);
});

// ==================== NAVIGATION ====================
async function openGroup(groupName) {
  activeGroup = groupName;
  flippedCards.clear();

  homeScreen.classList.remove('active');
  groupScreen.classList.add('active');

  activeGroupTitle.textContent = groupName;
  renderGroupSwitcher();

  await loadFromExcelServer(true);
  if (activeGroup) {
    activeGroupTitle.textContent = activeGroup;
    renderGroupSwitcher();
    renderCards();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
}

async function goHome() {
  activeGroup = null;
  groupScreen.classList.remove('active');
  homeScreen.classList.add('active');
  await loadFromExcelServer(true);
}

// ==================== RENDERING CARDS ====================
function updateGroupStats() {
  const list = getActiveStudents();
  const totalScore = list.reduce((sum, s) => sum + (Number(s.score) || 0), 0);
  const totalDone = list.reduce((sum, s) => sum + (Number(s.done) || 0), 0);
  const totalUndone = list.reduce((sum, s) => sum + (Number(s.undone) || 0), 0);

  statCount.textContent = list.length;
  statTotalScore.textContent = formatScore(totalScore);
  statTotalScore.style.color = totalScore > 0 ? '#34d399' : totalScore < 0 ? '#f87171' : '#ffffff';
  statDone.textContent = totalDone;
  statUndone.textContent = totalUndone;
}

function renderCards() {
  const list = getActiveStudents();
  updateGroupStats();

  if (list.length === 0) {
    cardsGrid.innerHTML = `
      <div class="empty-state">
        <h3>Hozircha talabalar yo‘q</h3>
        <p style="margin-top:8px;"><strong>E:\\test\\talabalar royxati.xlsx</strong> fayliga talabalar kiriting yoki <strong>Talaba qo‘shish</strong> tugmasini bosing.</p>
      </div>
    `;
    return;
  }

  cardsGrid.innerHTML = list
    .map((student, idx) => {
      const numStr = String(idx + 1).padStart(2, '0');
      const isFlipped = flippedCards.has(student.id);
      const pickedCount = Number(student.picked) || ((Number(student.done) || 0) + (Number(student.undone) || 0));
      const isEvaluated = pickedCount > 0;
      const scoreClass = student.score > 0 ? 'pos' : student.score < 0 ? 'neg' : '';
      const delay = Math.min(idx * 0.04, 0.48);

      return `
        <div class="flip-card ${isFlipped ? 'flipped' : ''} ${isEvaluated ? 'evaluated' : ''}" data-id="${escapeHtml(student.id)}" style="animation-delay:${delay}s">
          <div class="flip-card-inner">
            <!-- FRONT SIDE (Card Cover — Name Hidden) -->
            <div class="flip-face flip-front">
              <div class="front-top">
                <span class="card-index-badge">#${numStr}</span>
                <div class="front-top-right">
                  <span class="picked-badge ${isEvaluated ? '' : 'hidden'}" title="Tanlangan soni">${pickedCount}</span>
                  <span class="mini-score-pill ${scoreClass}">${formatScore(student.score)} ball</span>
                </div>
              </div>
              <div class="front-center">
                <div class="mystery-avatar">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8">
                    <path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/>
                    <circle cx="12" cy="7" r="4"/>
                  </svg>
                </div>
                <div class="front-label">Talaba #${numStr}</div>
              </div>
              <div class="front-footer">
                <span class="tap-dot"></span>
                <span>${isEvaluated ? 'Tanlangan (' + pickedCount + ') • Ochish uchun bosing' : 'Ism-familiyani ko‘rish uchun bosing'}</span>
              </div>
            </div>

            <!-- BACK SIDE (Student Name + Bajardi / Bajarmadi) -->
            <div class="flip-face flip-back">
              <div class="back-top">
                <span class="card-index-badge">#${numStr}</span>
                <div class="card-tools">
                  <button class="icon-btn edit-btn" data-action="edit" title="Tahrirlash">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
                  </button>
                  <button class="icon-btn delete-btn" data-action="delete" title="O‘chirish">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/></svg>
                  </button>
                  <button class="icon-btn flip-back-btn" data-action="flip" title="Kartochkani yopish">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg>
                  </button>
                </div>
              </div>

              <div class="student-info">
                <div class="student-name">${escapeHtml(student.name)}</div>
                <div class="score-display-wrap ${scoreClass}">
                  <span class="score-display-label">Ball:</span>
                  <span class="score-number">${formatScore(student.score)}</span>
                </div>
              </div>

              <div class="vote-buttons">
                <button class="btn-vote btn-bajardi" data-action="bajardi">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6"><polyline points="20 6 9 17 4 12"/></svg>
                  <span>Bajardi</span>
                </button>
                <button class="btn-vote btn-bajarmadi" data-action="bajarmadi">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                  <span>Bajarmadi</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      `;
    })
    .join('');
}

// ==================== CARD INTERACTIONS ====================
cardsGrid.addEventListener('click', (e) => {
  const cardEl = e.target.closest('.flip-card');
  if (!cardEl) return;
  const studentId = cardEl.dataset.id;
  const actionBtn = e.target.closest('[data-action]');

  if (actionBtn) {
    e.stopPropagation();
    const action = actionBtn.dataset.action;
    if (action === 'bajardi') {
      handleScoreChange(studentId, +1, cardEl, actionBtn);
    } else if (action === 'bajarmadi') {
      handleScoreChange(studentId, -1, cardEl, actionBtn);
    } else if (action === 'flip') {
      toggleFlip(studentId, cardEl);
    } else if (action === 'edit') {
      openEditStudentModal(studentId);
    } else if (action === 'delete') {
      deleteStudent(studentId);
    }
    return;
  }

  toggleFlip(studentId, cardEl);
});

function toggleFlip(studentId, cardEl) {
  if (cardEl.dataset.closing === '1') return;
  if (flippedCards.has(studentId)) {
    flippedCards.delete(studentId);
    cardEl.classList.remove('flipped');
  } else {
    flippedCards.add(studentId);
    cardEl.classList.add('flipped');
  }
}

function handleScoreChange(studentId, delta, cardEl, btnEl) {
  if (cardEl.dataset.closing === '1') return;
  const list = getActiveStudents();
  const student = list.find((s) => s.id === studentId);
  if (!student) return;

  cardEl.dataset.closing = '1';
  student.score = (Number(student.score) || 0) + delta;
  if (delta > 0) student.done = (Number(student.done) || 0) + 1;
  else student.undone = (Number(student.undone) || 0) + 1;
  student.picked = (Number(student.done) || 0) + (Number(student.undone) || 0);

  const scoreClass = student.score > 0 ? 'pos' : student.score < 0 ? 'neg' : '';
  const scoreWrap = cardEl.querySelector('.score-display-wrap');
  const scoreNum = cardEl.querySelector('.score-number');
  const miniPill = cardEl.querySelector('.mini-score-pill');
  const pickedBadge = cardEl.querySelector('.picked-badge');
  const frontFooterText = cardEl.querySelector('.front-footer span:last-child');
  const backFace = cardEl.querySelector('.flip-back');

  scoreWrap.className = `score-display-wrap ${scoreClass}`;
  scoreNum.textContent = formatScore(student.score);
  scoreNum.classList.remove('pop');
  void scoreNum.offsetWidth;
  scoreNum.classList.add('pop');
  setTimeout(() => scoreNum.classList.remove('pop'), 220);

  miniPill.className = `mini-score-pill ${scoreClass}`;
  miniPill.textContent = `${formatScore(student.score)} ball`;

  cardEl.classList.add('evaluated');
  pickedBadge.textContent = student.picked;
  pickedBadge.classList.remove('hidden');
  if (frontFooterText) {
    frontFooterText.textContent = `Tanlangan (${student.picked}) • Ochish uchun bosing`;
  }

  backFace.classList.remove('pulse-green', 'pulse-red');
  void backFace.offsetWidth;
  backFace.classList.add(delta > 0 ? 'pulse-green' : 'pulse-red');

  spawnFloatingDelta(btnEl, delta);
  updateGroupStats();
  saveState();

  setTimeout(() => {
    flippedCards.delete(studentId);
    cardEl.classList.remove('flipped');
    setTimeout(() => {
      delete cardEl.dataset.closing;
    }, 350);
  }, 450);
}

function spawnFloatingDelta(anchorEl, delta) {
  const rect = anchorEl.getBoundingClientRect();
  const el = document.createElement('div');
  el.className = `float-delta ${delta > 0 ? 'plus' : 'minus'}`;
  el.textContent = delta > 0 ? '+1' : '-1';
  el.style.left = `${rect.left + rect.width / 2}px`;
  el.style.top = `${rect.top}px`;
  document.body.appendChild(el);
  setTimeout(() => el.remove(), 900);
}

// ==================== TOOLBAR ACTIONS ====================
document.getElementById('btn-random-student').addEventListener('click', () => {
  const allCards = Array.from(document.querySelectorAll('.flip-card'));
  if (allCards.length === 0) return;

  const unpickedCards = allCards.filter((c) => !c.classList.contains('evaluated'));
  const pool = unpickedCards.length > 0 ? unpickedCards : allCards;

  let step = 0;
  const totalSteps = Math.min(14, pool.length * 2 + 4);
  let lastCard = null;

  const interval = setInterval(() => {
    if (lastCard) lastCard.classList.remove('spotlight');
    const pick = pool[Math.floor(Math.random() * pool.length)];
    pick.classList.add('spotlight');
    lastCard = pick;
    step++;

    if (step >= totalSteps) {
      clearInterval(interval);
      const id = pick.dataset.id;
      flippedCards.add(id);
      pick.classList.add('flipped');
      pick.scrollIntoView({ behavior: 'smooth', block: 'center' });
      setTimeout(() => pick.classList.remove('spotlight'), 2200);
    }
  }, 85);
});

document.getElementById('btn-reset-scores').addEventListener('click', () => {
  if (!confirm(`"${activeGroup}" guruhidagi barcha talabalar balli va belgilarini 0 ga qaytarasizmi?`)) return;
  getActiveStudents().forEach((s) => {
    s.score = 0;
    s.done = 0;
    s.undone = 0;
    s.picked = 0;
  });
  flippedCards.clear();
  saveState();
  renderCards();
  showToast('Barcha ballar va belgilar 0 ga qaytarildi.', 'info');
});

// ==================== ADD / EDIT / DELETE STUDENT ====================
function openAddStudentModal() {
  modalTitle.textContent = `Yangi talaba qo'shish (${activeGroup})`;
  studentEditId.value = '';
  studentNameInput.value = '';
  studentModal.classList.add('open');
  setTimeout(() => studentNameInput.focus(), 60);
}

function openEditStudentModal(studentId) {
  const st = getActiveStudents().find((s) => s.id === studentId);
  if (!st) return;
  modalTitle.textContent = 'Talaba ismini tahrirlash';
  studentEditId.value = st.id;
  studentNameInput.value = st.name;
  studentModal.classList.add('open');
  setTimeout(() => studentNameInput.focus(), 60);
}

function closeStudentModal() {
  studentModal.classList.remove('open');
}

function deleteStudent(studentId) {
  const groupObj = getActiveGroupObj();
  if (!groupObj) return;
  const st = groupObj.students.find((s) => s.id === studentId);
  if (!st) return;
  if (!confirm(`"${st.name}" ni ro‘yxatdan o‘chirasizmi?`)) return;
  groupObj.students = groupObj.students.filter((s) => s.id !== studentId);
  flippedCards.delete(studentId);
  saveState();
  renderCards();
  showToast(`"${st.name}" o‘chirildi va Excel yangilandi.`, 'info');
}

studentForm.addEventListener('submit', (e) => {
  e.preventDefault();
  const name = studentNameInput.value.trim();
  if (!name) return;
  const groupObj = getActiveGroupObj();
  if (!groupObj) return;

  const editId = studentEditId.value;
  if (editId) {
    const st = groupObj.students.find((s) => s.id === editId);
    if (st) st.name = name;
    showToast('Talaba ismi yangilandi!', 'success');
  } else {
    groupObj.students.push({
      id: `st-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      name,
      score: 0,
      done: 0,
      undone: 0,
      picked: 0
    });
    showToast(`"${name}" qo‘shildi va Excelga yozildi!`, 'success');
  }

  closeStudentModal();
  saveState();
  renderCards();
});

document.getElementById('btn-add-student').addEventListener('click', openAddStudentModal);
document.getElementById('modal-close').addEventListener('click', closeStudentModal);
document.getElementById('modal-cancel').addEventListener('click', closeStudentModal);
studentModal.addEventListener('click', (e) => {
  if (e.target === studentModal) closeStudentModal();
});

document.getElementById('btn-back-home').addEventListener('click', goHome);
document.querySelectorAll('.btn-export-excel').forEach((btn) => {
  btn.addEventListener('click', exportExcelFile);
});

// ==================== TOASTS ====================
function showToast(message, type = 'info') {
  const container = document.getElementById('toast-container');
  const toast = document.createElement('div');
  toast.className = `toast ${type}`;
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateX(30px)';
    toast.style.transition = 'all 0.3s ease';
    setTimeout(() => toast.remove(), 300);
  }, 3400);
}

// ==================== SUBTLE ANIMATED PARTICLES ====================
(function initParticles() {
  const canvas = document.getElementById('particles-canvas');
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  let w, h, particles;

  function resize() {
    w = canvas.width = window.innerWidth;
    h = canvas.height = window.innerHeight;
    const count = Math.min(55, Math.floor((w * h) / 26000));
    particles = Array.from({ length: count }, () => ({
      x: Math.random() * w,
      y: Math.random() * h,
      r: Math.random() * 1.8 + 0.6,
      vx: (Math.random() - 0.5) * 0.35,
      vy: (Math.random() - 0.5) * 0.35,
      a: Math.random() * 0.5 + 0.2
    }));
  }

  function tick() {
    ctx.clearRect(0, 0, w, h);
    for (const p of particles) {
      p.x += p.vx;
      p.y += p.vy;
      if (p.x < 0) p.x = w;
      if (p.x > w) p.x = 0;
      if (p.y < 0) p.y = h;
      if (p.y > h) p.y = 0;

      ctx.beginPath();
      ctx.arc(p.x, p.y, p.r, 0, Math.PI * 2);
      ctx.fillStyle = `rgba(165, 180, 252, ${p.a})`;
      ctx.fill();
    }
    requestAnimationFrame(tick);
  }

  window.addEventListener('resize', resize);
  resize();
  tick();
})();

// Initial Load
loadFromExcelServer(false);
