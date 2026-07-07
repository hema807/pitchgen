'use strict';

let tone       = 'visionary';
let lastSlides = [];
let lastTitle  = '';

// Tone selector
document.querySelectorAll('.tone-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tone-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    tone = btn.dataset.tone;
  });
});

// ── Helpers ──────────────────────────────────────────────────
function esc(s) {
  return String(s)
    .replace(/&/g,'&amp;').replace(/</g,'&lt;')
    .replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
function showErr(msg) {
  const b = document.getElementById('errBox');
  b.textContent = msg; b.classList.add('on');
}
function hideErr() { document.getElementById('errBox').classList.remove('on'); }

// Progress steps
const STEPS = [
  [20,  'ps1', 'Analysing your prompt…'],
  [40,  'ps2', 'Detecting context & audience…'],
  [60,  'ps3', 'Structuring the narrative…'],
  [80,  'ps4', 'Writing slide content…'],
  [95,  'ps5', 'Adding speaker notes…'],
];
let stepIdx = 0, ticker = null;

function startProgress() {
  stepIdx = 0;
  document.querySelectorAll('.ps').forEach(p => {
    p.classList.remove('active', 'done');
  });
  document.getElementById('progFill').style.width = '0%';
  document.getElementById('progressCard').classList.add('on');

  activateStep(0);
  ticker = setInterval(() => {
    stepIdx++;
    if (stepIdx < STEPS.length) activateStep(stepIdx);
  }, 500);
}

function activateStep(i) {
  const [pct, id] = STEPS[i];
  document.getElementById('progFill').style.width = pct + '%';
  // Mark previous steps done
  for (let j = 0; j < i; j++) {
    const el = document.getElementById(STEPS[j][1]);
    if (el) { el.classList.remove('active'); el.classList.add('done'); }
  }
  const el = document.getElementById(id);
  if (el) el.classList.add('active');
}

function stopProgress() {
  clearInterval(ticker);
  document.getElementById('progFill').style.width = '100%';
  STEPS.forEach(([,id]) => {
    const el = document.getElementById(id);
    if (el) { el.classList.remove('active'); el.classList.add('done'); }
  });
  setTimeout(() => document.getElementById('progressCard').classList.remove('on'), 400);
}

// ── Reset ─────────────────────────────────────────────────────
function resetApp() {
  document.getElementById('output').classList.remove('on');
  document.getElementById('deckContainer').innerHTML = '';
  document.getElementById('deckMeta').innerHTML = '';
  document.getElementById('prompt').value = '';
  document.getElementById('genBtn').disabled = false;
  hideErr();
  lastSlides = []; lastTitle = '';
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ── Generate ──────────────────────────────────────────────────
async function generate() {
  const prompt = document.getElementById('prompt').value.trim();
  if (!prompt) { showErr('Please describe your idea or topic first.'); return; }
  hideErr();

  lastTitle  = prompt.split(' ').slice(0, 5).join(' ');
  document.getElementById('genBtn').disabled = true;
  document.getElementById('output').classList.remove('on');
  document.getElementById('deckContainer').innerHTML = '';

  startProgress();

  try {
    const res  = await fetch('/generate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ prompt, tone }),
    });
    const data = await res.json();
    stopProgress();

    if (!res.ok || data.error) throw new Error(data.error || 'Something went wrong.');

    lastSlides = data.slides;
    renderDeck(data.slides, prompt);

  } catch (err) {
    stopProgress();
    document.getElementById('genBtn').disabled = false;
    showErr('Error: ' + err.message);
  }
}

// ── Render ────────────────────────────────────────────────────
const ICONS = ['🎯','⚡','📊','💡','🛠️','💰','📈','⚔️','🚀','👥'];

function renderDeck(slides, prompt) {
  // Meta row
  const deckType = slides[0]?.deckType || 'Presentation';
  document.getElementById('deckMeta').innerHTML = `
    <div class="deck-meta-left">
      <span class="deck-meta-title">Your Pitch Deck</span>
      <span class="deck-badge badge-type">${esc(deckType)}</span>
      <span class="deck-badge badge-count">10 slides</span>
    </div>`;

  // Slide cards
  const container = document.getElementById('deckContainer');
  container.innerHTML = '';

  slides.forEach((slide, i) => {
    const card = document.createElement('div');
    card.className = 'slide-card' + (i === 0 ? ' open' : '');

    const bullets = (slide.bullets || []).map(b => `<li>${esc(b)}</li>`).join('');

    card.innerHTML = `
      <div class="slide-hdr" onclick="this.parentElement.classList.toggle('open')">
        <div class="slide-num">${slide.slideNumber}</div>
        <div class="slide-hdr-right">
          <div class="slide-ttl">${ICONS[i] || ''} ${esc(slide.title)}</div>
          <div class="slide-struct">${esc(slide.structure || '')}</div>
        </div>
        <svg class="slide-chev" viewBox="0 0 24 24" fill="none" stroke="currentColor"
             stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <polyline points="6 9 12 15 18 9"/>
        </svg>
      </div>
      <div class="slide-body">
        <div class="sec-lbl">Key Points</div>
        <ul class="bullets">${bullets}</ul>

        <div class="sec-lbl">Speaker Notes</div>
        <div class="notes-box">
          <div class="notes-label">
            <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                 stroke-width="2"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 013 3L7 19l-4 1 1-4L16.5 3.5z"/>
            </svg>
            Speaker Notes
          </div>
          ${esc(slide.speakerNotes || '')}
        </div>
      </div>`;
    container.appendChild(card);
  });

  document.getElementById('output').classList.add('on');
  document.getElementById('genBtn').disabled = false;
  document.getElementById('output').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// ── Export ────────────────────────────────────────────────────
async function exportDeck() {
  if (!lastSlides.length) return;
  const btn = document.getElementById('exportBtn');
  btn.disabled = true;
  btn.innerHTML = `
    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor"
         stroke-width="2"><circle cx="12" cy="12" r="10"/>
      <polyline points="12 6 12 12 16 14"/></svg> Preparing file…`;

  try {
    const res = await fetch('/export', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ slides: lastSlides, title: lastTitle }),
    });
    if (!res.ok) throw new Error('Export failed.');
    const blob = await res.blob();
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement('a');
    a.href     = url;
    a.download = lastTitle.replace(/[^\w\s-]/g,'').trim().replace(/\s+/g,'_').slice(0,40) + '_PitchDeck.pptx';
    a.click();
    URL.revokeObjectURL(url);
  } catch (err) {
    showErr('Export error: ' + err.message);
  } finally {
    btn.disabled = false;
    btn.innerHTML = `
      <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor"
           stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
        <polyline points="7 10 12 15 17 10"/>
        <line x1="12" y1="15" x2="12" y2="3"/></svg>
      Download PowerPoint (.pptx)`;
  }
}
