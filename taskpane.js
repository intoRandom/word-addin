'use strict';

/* ── Constants ───────────────────────────────────── */
const VALID_RATES   = [0.5, 0.75, 1, 1.25, 1.5];
const DEFAULT_RATE  = 1;
const STORAGE_RATE  = 'tts-rate';
const STORAGE_VOICE = 'tts-voice';

/* ── State ───────────────────────────────────────── */
const state = {
  paragraphs:    [],   // Word paragraph objects (text snapshots)
  currentIndex:  0,
  isPlaying:     false,
  isPaused:      false,
  utterance:     null,
  voice:         null,
  rate:          DEFAULT_RATE,
  isRecording:   false,
  recognition:   null,
};

/* ── DOM refs ────────────────────────────────────── */
const $ = id => document.getElementById(id);
const btnPrev    = $('btnPrev');
const btnPlay    = $('btnPlay');
const btnStop    = $('btnStop');
const btnNext    = $('btnNext');
const btnNote    = $('btnNote');
const noteIcon   = $('noteIcon');
const noteLabel  = $('noteLabel');
const voiceSelect = $('voiceSelect');
const rateSelect  = $('rateSelect');
const statusEl    = $('status');
const counterEl   = $('paragraphCounter');
const toastEl     = $('toast');

/* ── Helpers ─────────────────────────────────────── */
let toastTimer = null;
function showToast(msg, duration = 2800) {
  toastEl.textContent = msg;
  toastEl.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toastEl.classList.add('hidden'), duration);
}

function setStatus(msg) {
  statusEl.textContent = msg;
}

function updateCounter() {
  const total = state.paragraphs.length;
  counterEl.textContent = total
    ? `Párrafo ${state.currentIndex + 1} / ${total}`
    : 'Párrafo — / —';
}

/* ── Persistence ─────────────────────────────────── */
function loadPersistedSettings() {
  // Rate
  const savedRate = parseFloat(localStorage.getItem(STORAGE_RATE));
  state.rate = VALID_RATES.includes(savedRate) ? savedRate : DEFAULT_RATE;
  rateSelect.value = String(state.rate);

  // Voice name (applied after voices load)
  state._savedVoiceName = localStorage.getItem(STORAGE_VOICE) || null;
}

function saveRate(rate) {
  localStorage.setItem(STORAGE_RATE, rate);
}

function saveVoice(name) {
  localStorage.setItem(STORAGE_VOICE, name);
}

/* ── Voice loading ───────────────────────────────── */
function populateVoices() {
  const voices = window.speechSynthesis.getVoices();
  if (!voices.length) return;

  voiceSelect.innerHTML = '';

  voices.forEach((v, i) => {
    const opt = document.createElement('option');
    opt.value = i;
    opt.textContent = `${v.name} (${v.lang})`;
    voiceSelect.appendChild(opt);
  });

  // Restore saved voice or pick best default
  let targetIndex = 0;
  if (state._savedVoiceName) {
    const idx = voices.findIndex(v => v.name === state._savedVoiceName);
    if (idx !== -1) targetIndex = idx;
  } else {
    // Prefer Spanish voices
    const esIdx = voices.findIndex(v => v.lang.startsWith('es'));
    if (esIdx !== -1) targetIndex = esIdx;
  }

  voiceSelect.value = String(targetIndex);
  state.voice = voices[targetIndex];
}

/* ── Word integration ────────────────────────────── */
async function loadParagraphs() {
  try {
    await Word.run(async context => {
      const body = context.document.body;
      const paras = body.paragraphs;
      paras.load('text');
      await context.sync();

      // Filter empty paragraphs
      state.paragraphs = paras.items
        .map(p => p.text.trim())
        .filter(t => t.length > 0);

      updateCounter();
      setStatus(`${state.paragraphs.length} párrafos cargados`);
    });
  } catch (e) {
    setStatus('Error al cargar documento');
    console.error(e);
  }
}

async function selectParagraphInDoc(index) {
  try {
    await Word.run(async context => {
      const paras = context.document.body.paragraphs;
      paras.load('text');
      await context.sync();

      // Find the non-empty paragraph matching our index
      const nonEmpty = paras.items.filter(p => p.text.trim().length > 0);
      if (nonEmpty[index]) {
        nonEmpty[index].select();
        await context.sync();
      }
    });
  } catch (e) {
    console.error('selectParagraph:', e);
  }
}

async function insertComment(text) {
  try {
    await Word.run(async context => {
      const paras = context.document.body.paragraphs;
      paras.load('text');
      await context.sync();

      const nonEmpty = paras.items.filter(p => p.text.trim().length > 0);
      const para = nonEmpty[state.currentIndex];
      if (para) {
        para.insertComment(text);
        await context.sync();
        showToast('✅ Comentario insertado');
      }
    });
  } catch (e) {
    showToast('❌ Error al insertar comentario');
    console.error(e);
  }
}

/* ── TTS ─────────────────────────────────────────── */
function speak(text) {
  window.speechSynthesis.cancel();

  const u = new SpeechSynthesisUtterance(text);
  u.voice = state.voice;
  u.rate  = state.rate;
  u.lang  = state.voice ? state.voice.lang : 'es-MX';

  u.onstart = () => {
    state.isPlaying = true;
    state.isPaused  = false;
    btnPlay.textContent = '⏸';
    btnPlay.classList.remove('paused');
    setStatus('Leyendo...');
  };

  u.onend = () => {
    state.isPlaying = false;
    state.isPaused  = false;
    btnPlay.textContent = '▶';
    btnPlay.classList.remove('paused');
    setStatus('Listo');
  };

  u.onerror = (e) => {
    if (e.error === 'interrupted') return;
    state.isPlaying = false;
    btnPlay.textContent = '▶';
    setStatus('Error de voz');
  };

  state.utterance = u;
  window.speechSynthesis.speak(u);
}

function pauseResume() {
  if (!state.isPlaying && !state.isPaused) {
    // Start fresh
    const text = state.paragraphs[state.currentIndex];
    if (!text) { showToast('No hay texto en este párrafo'); return; }
    selectParagraphInDoc(state.currentIndex);
    speak(text);
    return;
  }

  if (state.isPaused) {
    window.speechSynthesis.resume();
    state.isPaused  = false;
    state.isPlaying = true;
    btnPlay.textContent = '⏸';
    btnPlay.classList.remove('paused');
    setStatus('Leyendo...');
  } else {
    window.speechSynthesis.pause();
    state.isPaused  = true;
    state.isPlaying = false;
    btnPlay.textContent = '▶';
    btnPlay.classList.add('paused');
    setStatus('Pausado');
  }
}

function stop() {
  window.speechSynthesis.cancel();
  state.isPlaying = false;
  state.isPaused  = false;
  btnPlay.textContent = '▶';
  btnPlay.classList.remove('paused');
  setStatus('Detenido');
}

function navigate(direction) {
  stop();
  const newIndex = state.currentIndex + direction;
  if (newIndex < 0 || newIndex >= state.paragraphs.length) {
    showToast(direction < 0 ? 'Primer párrafo' : 'Último párrafo');
    return;
  }
  state.currentIndex = newIndex;
  updateCounter();
  selectParagraphInDoc(state.currentIndex);

  const text = state.paragraphs[state.currentIndex];
  setStatus(`Párrafo ${state.currentIndex + 1}`);
  speak(text);
}

/* ── Speech Recognition (STT) ────────────────────── */
function startDictation() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) {
    showToast('Dictado no disponible en este sistema');
    return;
  }

  if (state.isRecording) {
    state.recognition?.stop();
    return;
  }

  stop(); // Stop TTS before recording

  const rec = new SR();
  rec.lang        = state.voice?.lang || 'es-MX';
  rec.interimResults = false;
  rec.maxAlternatives = 1;

  state.recognition = rec;
  state.isRecording = true;

  btnNote.classList.add('recording');
  noteIcon.textContent  = '⏹';
  noteLabel.textContent = 'Detener dictado';
  setStatus('Escuchando...');

  rec.onresult = async (event) => {
    const transcript = event.results[0][0].transcript.trim();
    if (transcript) {
      setStatus('Insertando comentario...');
      await insertComment(transcript);
    } else {
      showToast('No se detectó voz');
    }
  };

  rec.onerror = (e) => {
    console.error('STT error:', e.error);
    showToast(`Error de dictado: ${e.error}`);
  };

  rec.onend = () => {
    state.isRecording = false;
    btnNote.classList.remove('recording');
    noteIcon.textContent  = '🎙';
    noteLabel.textContent = 'Dictar Nota';
    setStatus('Listo');
  };

  rec.start();
}

/* ── Event listeners ─────────────────────────────── */
btnPlay.addEventListener('click', pauseResume);
btnStop.addEventListener('click', stop);
btnPrev.addEventListener('click', () => navigate(-1));
btnNext.addEventListener('click', () => navigate(1));
btnNote.addEventListener('click', startDictation);

voiceSelect.addEventListener('change', () => {
  const voices = window.speechSynthesis.getVoices();
  const idx = parseInt(voiceSelect.value, 10);
  state.voice = voices[idx] || null;
  if (state.voice) saveVoice(state.voice.name);
});

rateSelect.addEventListener('change', () => {
  const val = parseFloat(rateSelect.value);
  state.rate = VALID_RATES.includes(val) ? val : DEFAULT_RATE;
  saveRate(state.rate);
});

/* ── Init ────────────────────────────────────────── */
Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Word) {
    setStatus('Solo funciona en Word');
    return;
  }

  loadPersistedSettings();

  // Voices may load async
  if (window.speechSynthesis.onvoiceschanged !== undefined) {
    window.speechSynthesis.onvoiceschanged = populateVoices;
  }
  populateVoices(); // Try immediately (some browsers have them sync)

  await loadParagraphs();
  await selectParagraphInDoc(state.currentIndex);
});
