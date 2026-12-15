/**
 * TTT — Dynamic N-Group Interactive Card Scoring App
 * Features:
 * - Login & Password gate (both hidden by default, with eye toggle icons)
 * - Live sync with Google Sheets (unlimited groups & students)
 * - Opened card shows Ball + Bajardi count + Bajarmadi count side-by-side
 * - Card disappears smoothly after clicking Bajardi (+1) / Bajarmadi (-1) & remaining cards shuffle randomly
 * - "Boshidan boshlash" button next to "Tasodifiy talaba" restores all student cards for a fresh round
 */

// Google Sheets Web App URL (TTT Talabalar Bazasi — rasadbek910@gmail.com)
const GOOGLE_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbw9N0YYP--URVZWPnBp4gAsFt-qMuAC52dgoMjE872h5CTlNvgq95rSpoWbjdUZ71u0MQ/exec';
const CACHE_KEY = 'ttt_gs_cache_v1';
const ROUND_HIDDEN_KEY = 'ttt_round_hidden_v1';
const AUTH_SESSION_KEY = 'ttt_auth_ok_v1';

// Kirish ma'lumotlari (SHA-256 hash — default Login: admin | Parol: 12345)
const AUTH_LOGIN_HASH = '8c6976e5b5410415bde908bd4dee15dfb167a9c873fc4bb8a81f6f2ab448a918';
const AUTH_PASS_HASH  = '5994471abb01112afcc18159f6cc74b4f511b99806da59b3caf5a9c173cacfc5';

let groupsList = loadCachedGroups();
let completedByGroup = loadCompletedMap();
let activeGroup = null;
let flippedCards = new Set();
let displayOrder = [];
let isSaving = false;
let pendingSave = false;
let isLoading = false;
let localMutationVersion = 0;
let isInitialLoading = groupsList.length === 0;

// DOM Elements
const loginScreen = document.getElementById('login-screen');
const loginCard = document.getElementById('login-card');
const loginForm = document.getElementById('login-form');
const loginUsernameInput = document.getElementById('login-username');
const loginPasswordInput = document.getElementById('login-password');
const loginError = document.getElementById('login-error');

const homeScreen = document.getElementById('home-screen');
const groupScreen = document.getElementById('group-screen');
const groupButtonsGrid = document.getElementById('group-buttons-grid');
const cardsGrid = document.getElementById('cards-grid');
const activeGroupTitle = document.getElementById('active-group-title');

const statCount = document.getElementById('stat-count');
const statRemaining = document.getElementById('stat-remaining');
const statTotalScore = document.getElementById('stat-total-score');
const statDone = document.getElementById('stat-done');
const statUndone = document.getElementById('stat-undone');

// ==================== AUTHENTICATION ====================
async function sha256Hex(text) {
  if (window.crypto && window.crypto.subtle) {
    const data = new TextEncoder().encode(text);
    const hashBuf = await window.crypto.subtle.digest('SHA-256', data);
    return Array.from(new Uint8Array(hashBuf))
      .map((b) => b.toString(16).padStart(2, '0'))
      .join('');
  }
  // Fallback pure-JS SHA-256 for non-HTTPS file:// contexts
  return sha256Fallback(text);
}

function sha256Fallback(ascii) {
  function rightRotate(v, amount) { return (v >>> amount) | (v << (32 - amount)); }
  const maxWord = Math.pow(2, 32);
  let result = '';
  const words = [];
  const asciiBitLength = ascii.length * 8;
  let hash = sha256Fallback.h || [];
  let k = sha256Fallback.k || [];
  let primeCounter = k.length;
  const isComposite = {};
  for (let candidate = 2; primeCounter < 64; candidate++) {
    if (!isComposite[candidate]) {
      for (let i = 0; i < 313; i += candidate) isComposite[i] = candidate;
      hash[primeCounter] = (Math.pow(candidate, 0.5) * maxWord) | 0;
      k[primeCounter++] = (Math.pow(candidate, 1 / 3) * maxWord) | 0;
    }
  }
  sha256Fallback.h = hash;
  sha256Fallback.k = k;
  hash = hash.slice(0, 8);
  ascii += '\x80';
  while ((ascii.length % 64) - 56) ascii += '\x00';
  for (let i = 0; i < ascii.length; i++) {
    const j = ascii.charCodeAt(i);
    words[i >> 2] |= j << (((3 - i) % 4) * 8);
  }
  words[words.length] = (asciiBitLength / maxWord) | 0;
  words[words.length] = asciiBitLength;
  for (let j = 0; j < words.length;) {
    const w = words.slice(j, (j += 16));
    const oldHash = hash.slice(0);
    for (let i = 0; i < 64; i++) {
      const w15 = w[i - 15], w2 = w[i - 2];
      const a = hash[0], e = hash[4];
      const temp1 = hash[7]
        + (rightRotate(e, 6) ^ rightRotate(e, 11) ^ rightRotate(e, 25))
        + ((e & hash[5]) ^ ((~e) & hash[6]))
        + k[i]
        + (w[i] = i < 16 ? w[i] : (
          w[i - 16]
          + (rightRotate(w15, 7) ^ rightRotate(w15, 18) ^ (w15 >>> 3))
          + w[i - 7]
          + (rightRotate(w2, 17) ^ rightRotate(w2, 19) ^ (w2 >>> 10))
        ) | 0);
      const temp2 = (rightRotate(a, 2) ^ rightRotate(a, 13) ^ rightRotate(a, 22))
        + ((a & hash[1]) ^ (a & hash[2]) ^ (hash[1] & hash[2]));
      hash = [(temp1 + temp2) | 0].concat(hash);
      hash[4] = (hash[4] + temp1) | 0;
      hash.pop();
    }
    for (let i = 0; i < 8; i++) hash[i] = (hash[i] + oldHash[i]) | 0;
  }
  for (let i = 0; i < 8; i++) {
    for (let j = 3; j + 1; j--) {
      const b = (hash[i] >> (j * 8)) & 255;
      result += (b < 16 ? '0' : '') + b.toString(16);
    }
  }
  return result;
}

function isAuthenticated() {
  try {
    return sessionStorage.getItem(AUTH_SESSION_KEY) === '1';
  } catch (e) {
    return false;
  }
}

function showAuthenticatedApp() {
  loginScreen.classList.remove('active');
  groupScreen.classList.remove('active');
  homeScreen.classList.add('active');
  renderHomeGroups();
  loadFromGoogleSheets(false);
}

function lockToLoginScreen() {
  try { sessionStorage.removeItem(AUTH_SESSION_KEY); } catch (e) {}
  activeGroup = null;
  flippedCards.clear();
  homeScreen.classList.remove('active');
  groupScreen.classList.remove('active');
  loginScreen.classList.add('active');
  loginUsernameInput.value = '';
  loginPasswordInput.value = '';
  loginUsernameInput.type = 'password';
  loginPasswordInput.type = 'password';
  document.querySelectorAll('.toggle-eye-btn').forEach((btn) => {
    btn.querySelector('.eye-open').classList.remove('hidden');
    btn.querySelector('.eye-closed').classList.add('hidden');
  });
  loginError.textContent = '';
  setTimeout(() => loginUsernameInput.focus(), 60);
}

// Eye toggle buttons for BOTH Login and Password
document.querySelectorAll('.toggle-eye-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    const input = document.getElementById(btn.dataset.target);
    if (!input) return;
    const isHidden = input.type === 'password';
    input.type = isHidden ? 'text' : 'password';
    btn.querySelector('.eye-open').classList.toggle('hidden', isHidden);
    btn.querySelector('.eye-closed').classList.toggle('hidden', !isHidden);
    input.focus();
  });
});

loginForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  const userVal = loginUsernameInput.value.trim();
  const passVal = loginPasswordInput.value;

  const [uHash, pHash] = await Promise.all([sha256Hex(userVal), sha256Hex(passVal)]);
  if (uHash === AUTH_LOGIN_HASH && pHash === AUTH_PASS_HASH) {
    loginError.textContent = '';
    try { sessionStorage.setItem(AUTH_SESSION_KEY, '1'); } catch (err) {}
    showAuthenticatedApp();
  } else {
    loginError.textContent = 'Login yoki parol noto‘g‘ri!';
    loginCard.classList.remove('shake');
    void loginCard.offsetWidth;
    loginCard.classList.add('shake');
  }
});

document.getElementById('btn-logout').addEventListener('click', lockToLoginScreen);

// ==================== CACHE & ROUND HIDDEN HELPERS ====================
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

function loadCompletedMap() {
  try {
    const raw = localStorage.getItem(ROUND_HIDDEN_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch (e) {}
  return {};
}

function saveCompletedMap() {
  try {
    localStorage.setItem(ROUND_HIDDEN_KEY, JSON.stringify(completedByGroup));
  } catch (e) {}
}

function getHiddenIdsSet(groupName) {
  const arr = completedByGroup[groupName];
  return new Set(Array.isArray(arr) ? arr : []);
}

function markCardHiddenInRound(groupName, studentId) {
  const set = getHiddenIdsSet(groupName);
  set.add(studentId);
  completedByGroup[groupName] = Array.from(set);
  saveCompletedMap();
}

function resetRoundForGroup(groupName) {
  completedByGroup[groupName] = [];
  saveCompletedMap();
}

function getActiveGroupObj() {
  return groupsList.find((g) => g.name === activeGroup) || null;
}

function getActiveStudents() {
  const g = getActiveGroupObj();
  return g ? g.students : [];
}

function getVisibleStudents() {
  const hiddenSet = getHiddenIdsSet(activeGroup);
  return getActiveStudents().filter((s) => !hiddenSet.has(s.id));
}

function shuffleDisplayOrder(movedStudentId = null) {
  const ids = getVisibleStudents().map((s) => s.id);
  if (ids.length <= 1) {
    displayOrder = ids;
    return;
  }

  const prevOrder = displayOrder.filter((id) => ids.includes(id));
  const prevIdx = movedStudentId ? prevOrder.indexOf(movedStudentId) : -1;

  for (let attempt = 0; attempt < 15; attempt++) {
    const arr = ids.slice();
    for (let i = arr.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [arr[i], arr[j]] = [arr[j], arr[i]];
    }
    const sameAsPrev = prevOrder.length === arr.length && arr.every((id, k) => id === prevOrder[k]);
    const sameSlotForMoved = prevIdx !== -1 && arr[prevIdx] === movedStudentId;
    if (!sameAsPrev && !sameSlotForMoved) {
      displayOrder = arr;
      return;
    }
  }

  displayOrder = prevOrder.length === ids.length
    ? prevOrder.slice(1).concat(prevOrder[0])
    : ids.reverse();
}

function getOrderedVisibleStudents() {
  const list = getVisibleStudents();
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
    const res = await fetch(endpoint);
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const data = await res.json();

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
    if (activeGroup && flippedCards.size === 0) {
      if (displayOrder.length === 0) shuffleDisplayOrder();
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

window.addEventListener('focus', () => {
  if (isAuthenticated() && !isSaving && !pendingSave && flippedCards.size === 0) {
    loadFromGoogleSheets(true);
  }
});

// ==================== DYNAMIC GROUP BUTTONS ====================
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

groupButtonsGrid.addEventListener('click', (e) => {
  const btn = e.target.closest('.group-hero-btn');
  if (!btn) return;
  openGroup(btn.dataset.group);
});

// ==================== INSTANT NAVIGATION ====================
function openGroup(groupName) {
  activeGroup = groupName;
  flippedCards.clear();
  shuffleDisplayOrder();

  homeScreen.classList.remove('active');
  groupScreen.classList.add('active');

  activeGroupTitle.textContent = groupName;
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
  const remainingCount = getVisibleStudents().length;
  const totalScore = list.reduce((sum, s) => sum + (Number(s.score) || 0), 0);
  const totalDone = list.reduce((sum, s) => sum + (Number(s.done) || 0), 0);
  const totalUndone = list.reduce((sum, s) => sum + (Number(s.undone) || 0), 0);

  statCount.textContent = list.length;
  if (statRemaining) statRemaining.textContent = remainingCount;
  statTotalScore.textContent = formatScore(totalScore);
  statTotalScore.style.color = totalScore > 0 ? '#34d399' : totalScore < 0 ? '#f87171' : '#ffffff';
  statDone.textContent = totalDone;
  statUndone.textContent = totalUndone;
}

function renderCards() {
  const allStudents = getActiveStudents();
  const visibleList = getOrderedVisibleStudents();
  updateGroupStats();

  if (allStudents.length === 0) {
    cardsGrid.innerHTML = `
      <div class="empty-state">
        <h3>Hozircha talabalar yo‘q</h3>
        <p style="margin-top:8px;">Talabalarni <strong>Google Sheets</strong> jadvaliga kiriting — bu yerda avtomatik chiqadi.</p>
      </div>
    `;
    return;
  }

  if (visibleList.length === 0) {
    cardsGrid.innerHTML = `
      <div class="empty-state">
        <h3>Barcha talabalar baholandi!</h3>
        <p style="margin-top:8px; margin-bottom:18px;">Hamma talabalarni qaytadan chiqarish uchun <strong>Boshidan boshlash</strong> tugmasini bosing.</p>
        <button type="button" class="btn-action btn-restart" id="btn-empty-restart">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg>
          <span>Boshidan boshlash</span>
        </button>
      </div>
    `;
    const emptyBtn = document.getElementById('btn-empty-restart');
    if (emptyBtn) emptyBtn.addEventListener('click', restartRound);
    return;
  }

  cardsGrid.innerHTML = visibleList
    .map((student, idx) => {
      const numStr = String(idx + 1).padStart(2, '0');
      const isFlipped = flippedCards.has(student.id);
      const scoreClass = student.score > 0 ? 'pos' : student.score < 0 ? 'neg' : '';
      const doneCount = Number(student.done) || 0;
      const undoneCount = Number(student.undone) || 0;

      return `
        <div class="flip-card ${isFlipped ? 'flipped' : ''}" data-id="${escapeHtml(student.id)}">
          <div class="flip-card-inner">
            <div class="flip-face flip-front">
              <div class="front-top">
                <span class="card-index-badge">#${numStr}</span>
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
                <span>Ism-familiyani ko‘rish uchun bosing</span>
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
                <div class="card-metrics-row">
                  <div class="score-display-wrap ${scoreClass}">
                    <span class="score-display-label">Ball:</span>
                    <span class="score-number">${formatScore(student.score)}</span>
                  </div>
                  <div class="card-count-pill done-pill" title="Bajardi soni">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6"><polyline points="20 6 9 17 4 12"/></svg>
                    <span class="done-count-num">${doneCount}</span>
                  </div>
                  <div class="card-count-pill undone-pill" title="Bajarmadi soni">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
                    <span class="undone-count-num">${undoneCount}</span>
                  </div>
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
    cardEl.dataset.closing = '1';
    flippedCards.delete(studentId);
    cardEl.classList.remove('flipped');
    setTimeout(() => {
      delete cardEl.dataset.closing;
      if (activeGroup) {
        flippedCards.clear();
        shuffleDisplayOrder(studentId);
        renderCards();
      }
    }, 380);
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
  const doneNum = cardEl.querySelector('.done-count-num');
  const undoneNum = cardEl.querySelector('.undone-count-num');
  const backFace = cardEl.querySelector('.flip-back');

  scoreWrap.className = `score-display-wrap ${scoreClass}`;
  scoreNum.textContent = formatScore(student.score);
  scoreNum.classList.remove('pop');
  void scoreNum.offsetWidth;
  scoreNum.classList.add('pop');
  setTimeout(() => scoreNum.classList.remove('pop'), 220);

  if (doneNum) doneNum.textContent = student.done;
  if (undoneNum) undoneNum.textContent = student.undone;

  backFace.classList.remove('pulse-green', 'pulse-red');
  void backFace.offsetWidth;
  backFace.classList.add(delta > 0 ? 'pulse-green' : 'pulse-red');

  spawnFloatingDelta(btnEl, delta);
  // Hide/remove this card from the current round so remaining count updates immediately!
  markCardHiddenInRound(activeGroup, studentId);
  updateGroupStats();
  saveState();

  setTimeout(() => {
    cardEl.classList.add('card-vanish');
    setTimeout(() => {
      flippedCards.delete(studentId);
      if (activeGroup) {
        flippedCards.clear();
        shuffleDisplayOrder(studentId);
        renderCards();
      }
    }, 340);
  }, 420);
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
function restartRound() {
  if (!activeGroup) return;
  resetRoundForGroup(activeGroup);
  flippedCards.clear();
  shuffleDisplayOrder();
  renderCards();
  if (!isSaving && !pendingSave) loadFromGoogleSheets(true);
}

document.getElementById('btn-restart-round').addEventListener('click', restartRound);

document.getElementById('btn-random-student').addEventListener('click', () => {
  const allCards = Array.from(document.querySelectorAll('.flip-card:not(.card-vanish)'));
  if (allCards.length === 0) {
    showToast('Barcha talabalar baholangan — "Boshidan boshlash" ni bosing.', 'info');
    return;
  }

  if (allCards.length === 1) {
    const only = allCards[0];
    flippedCards.add(only.dataset.id);
    only.classList.add('flipped');
    only.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }

  let step = 0;
  const totalSteps = Math.min(10, allCards.length * 2 + 2);
  let lastCard = null;

  const interval = setInterval(() => {
    if (lastCard) lastCard.classList.remove('spotlight');
    const pick = allCards[Math.floor(Math.random() * allCards.length)];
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

// ==================== INITIALIZATION ====================
if (isAuthenticated()) {
  showAuthenticatedApp();
} else {
  loginScreen.classList.add('active');
  setTimeout(() => loginUsernameInput.focus(), 60);
}
