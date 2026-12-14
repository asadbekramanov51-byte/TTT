/**
 * TTT — Dynamic N-Group Interactive Card Scoring App (Ultra-Fast 60fps Edition)
 * - Instant 0ms render from local cache + live background sync with Google Sheets
 * - Simple CORS-safe fetch (no preflight block on Google Apps Script)
 * - Silent queued auto-save on every Bajardi (+1) / Bajarmadi (-1) click
 */

// Google Sheets Web App URL (TTT Talabalar Bazasi — rasadbek910@gmail.com)
const GOOGLE_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbw9N0YYP--URVZWPnBp4gAsFt-qMuAC52dgoMjE872h5CTlNvgq95rSpoWbjdUZ71u0MQ/exec';
const CACHE_KEY = 'ttt_gs_cache_v1';

let groupsList = loadCachedGroups();
let activeGroup = null;
let flippedCards = new Set();
let displayOrder = []; // Randomized card order (without scrambling Google Sheets rows!)
let isSaving = false;
let pendingSave = false;
let isLoading = false;
let localMutationVersion = 0;
let isInitialLoading = groupsList.length === 0;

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

// ==================== CACHE & HELPERS ====================
function loadCachedGroups() {
  try {
    const raw = localStorage.getItem(CACHE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) {}
  return [];
}

function saveCache() {
  try {
    localStorage.setItem(CACHE_KEY, JSON.stringify(groupsList));
  } catch (e) {}
}

function getActiveGroupObj() {
  return groupsList.find((g) => g.name === activeGroup) || null;
}

function getActiveStudents() {
  const g = getActiveGroupObj();
  return g ? g.students : [];
}

function shuffleDisplayOrder() {
  const ids = getActiveStudents().map((s) => s.id);
  for (let i = ids.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [ids[i], ids[j]] = [ids[j], ids[i]];
  }
  displayOrder = ids;
}

function getOrderedStudents() {
  const list = getActiveStudents();
  if (list.length === 0) return [];
  const byId = new Map(list.map((s) => [s.id, s]));
  const ordered = [];
  const seen = new Set();

  for (const id of displayOrder) {
    if (byId.has(id) && !seen.has(id)) {
      ordered.push(byId.get(id));
      seen.add(id);
    }
  }
  // Include any newly added students from Google Sheets
  for (const s of list) {
    if (!seen.has(s.id)) {
      ordered.push(s);
      seen.add(s.id);
    }
  }
  return ordered;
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

// ==================== LIVE GOOGLE SHEETS SYNC ====================
async function loadFromGoogleSheets(silent = true) {
  if (isLoading || isSaving || pendingSave) return;
  const startVersion = localMutationVersion;
  isLoading = true;
  const endpoint = `${GOOGLE_SCRIPT_URL}?t=${Date.now()}`;

  try {
    // Simple GET without custom headers avoids CORS preflight on Google Apps Script
    const res = await fetch(endpoint);
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const data = await res.json();

    // If user clicked Bajardi/Bajarmadi while this GET was in flight, discard stale server data!
    if (localMutationVersion !== startVersion || isSaving || pendingSave) {
      return;
    }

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
    }

    isInitialLoading = false;
    saveCache();

    const validIds = new Set();
    groupsList.forEach((g) => g.students.forEach((s) => validIds.add(s.id)));
    for (const id of Array.from(flippedCards)) {
      if (!validIds.has(id)) flippedCards.delete(id);
    }

    if (activeGroup && !groupsList.some((g) => g.name === activeGroup)) {
      goHome();
      return;
    }

    renderHomeGroups();
    renderGroupSwitcher();
    // Never destroy/rebuild card DOM while user has a card flipped open!
    if (activeGroup && flippedCards.size === 0) {
      renderCards();
    }
  } catch (err) {
    console.error('Google Sheets yuklashda xatolik:', err);
    isInitialLoading = false;
    renderHomeGroups();
    if (!silent) showToast('Bazaga ulanib bo‘lmadi. Internetni tekshiring.', 'error');
  } finally {
    isLoading = false;
  }
}

async function saveState() {
  localMutationVersion++;
  saveCache();
  renderHomeGroups();
  if (isSaving) {
    pendingSave = true;
    return;
  }
  isSaving = true;
  try {
    const res = await fetch(GOOGLE_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ groups: groupsList })
    });
    if (!res.ok) throw new Error('HTTP ' + res.status);
  } catch (err) {
    console.error('Saqlashda xatolik:', err);
    showToast('Bazaga saqlab bo‘lmadi. Internetni tekshiring.', 'error');
  } finally {
    isSaving = false;
    if (pendingSave) {
      pendingSave = false;
      saveState();
    }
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

// Silently refresh from Google Sheets when user returns to this tab (only when safe)
window.addEventListener('focus', () => {
  if (!isSaving && !pendingSave && flippedCards.size === 0) {
    loadFromGoogleSheets(true);
  }
});

// ==================== DYNAMIC GROUP BUTTONS & SWITCHER ====================
function renderHomeGroups() {
  if (!groupButtonsGrid) return;

  if (groupsList.length === 0) {
    groupButtonsGrid.innerHTML = isInitialLoading
      ? `<div class="empty-state"><h3>Guruhlar yuklanmoqda...</h3><p style="margin-top:8px;">Google Sheets bazasidan olinmoqda, 1-2 soniya kuting.</p></div>`
      : `<div class="empty-state"><h3>Guruhlar topilmadi</h3><p style="margin-top:8px;">Internet aloqasini tekshirib, sahifani yangilang.</p></div>`;
    return;
  }

  groupButtonsGrid.innerHTML = groupsList
    .map((g, idx) => {
      const themeNum = (idx % 4) + 1;
      const total = g.students.reduce((acc, s) => acc + (Number(s.score) || 0), 0);
      return `
        <button class="group-hero-btn group-btn-${themeNum}" data-group="${escapeHtml(g.name)}">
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

if (groupSwitcher) {
  groupSwitcher.addEventListener('click', (e) => {
    const tab = e.target.closest('.switch-tab');
    if (!tab) return;
    openGroup(tab.dataset.group);
  });
}

// ==================== INSTANT NAVIGATION ====================
function openGroup(groupName) {
  activeGroup = groupName;
  flippedCards.clear();
  shuffleDisplayOrder();

  homeScreen.classList.remove('active');
  groupScreen.classList.add('active');

  activeGroupTitle.textContent = groupName;
  renderGroupSwitcher();
  renderCards();
  window.scrollTo({ top: 0, behavior: 'auto' });
}

function goHome() {
  activeGroup = null;
  flippedCards.clear();
  groupScreen.classList.remove('active');
  homeScreen.classList.add('active');
  renderHomeGroups();
  if (!isSaving && !pendingSave) loadFromGoogleSheets(true);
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
  const list = getOrderedStudents();
  updateGroupStats();

  if (list.length === 0) {
    cardsGrid.innerHTML = `
      <div class="empty-state">
        <h3>Hozircha talabalar yo‘q</h3>
        <p style="margin-top:8px;">Talabalarni <strong>Google Sheets</strong> jadvaliga kiriting — bu yerda avtomatik chiqadi.</p>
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

      return `
        <div class="flip-card ${isFlipped ? 'flipped' : ''} ${isEvaluated ? 'evaluated' : ''}" data-id="${escapeHtml(student.id)}">
          <div class="flip-card-inner">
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

            <div class="flip-face flip-back">
              <div class="back-top">
                <span class="card-index-badge">#${numStr}</span>
                <div class="card-tools">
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
    // Shuffle cards randomly after closing a revealed card
    setTimeout(() => {
      if (flippedCards.size === 0 && activeGroup) {
        shuffleDisplayOrder();
        renderCards();
      }
    }, 440);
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
      // Shuffle all student cards randomly after each evaluation!
      if (flippedCards.size === 0 && activeGroup) {
        shuffleDisplayOrder();
        renderCards();
      }
    }, 440);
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
  const totalSteps = Math.min(10, pool.length * 2 + 2);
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
      setTimeout(() => pick.classList.remove('spotlight'), 1800);
    }
  }, 85);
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

// Instant render from cache + immediate background sync with Google Sheets
renderHomeGroups();
loadFromGoogleSheets(false);
