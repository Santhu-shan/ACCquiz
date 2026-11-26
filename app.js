const state = {
  workbooks: [],
  mode: 'practice',
  visibleQuestions: [],
  index: 0,
  selectedAnswers: {},
  topicEntries: [],
  topicFilter: 'all',
  progress: readProgress(),
};

const progressStorageKey = 'quizroom-topic-progress-v1';
function readProgress() {
  try { return JSON.parse(localStorage.getItem('quizroom-topic-progress-v1') || '{}'); }
  catch { return {}; }
}
function saveProgress() {
  try { localStorage.setItem(progressStorageKey, JSON.stringify(state.progress)); }
  catch { /* Progress remains available for the current session. */ }
}

const views = ['welcome-view', 'quiz-view', 'empty-view'];
const byId = id => document.getElementById(id);
const showView = id => views.forEach(view => byId(view).classList.toggle('hidden', view !== id));
const clean = value => String(value ?? '').trim();
const headerKey = value => clean(value).toLowerCase().replace(/[^a-z0-9]/g, '');
const fieldMap = {
  no: ['no', 'number', 'sno', 'serialno'],
  topic: ['topic', 'category', 'subject', 'unit', 'chapter'],
  question: ['question', 'questions'],
  a: ['optiona', 'a', 'answera', 'choicea'],
  b: ['optionb', 'b', 'answerb', 'choiceb'],
  c: ['optionc', 'c', 'answerc', 'choicec'],
  d: ['optiond', 'd', 'answerd', 'choiced'],
  answer: ['answer', 'answerkey', 'correctanswer', 'correctoption', 'correct', 'key'],
};

function parseRows(rows, fallbackTopic = 'General') {
  const questions = [];
  let columns = null;
  let sectionTopic = '';
  let sequence = 0;
  const formatTopic = value => clean(value).replace(/^\s*\d+\s*[.)-]\s*/, '');

  for (const row of rows) {
    const normalized = row.map(headerKey);
    const candidate = Object.fromEntries(Object.entries(fieldMap).map(([key, aliases]) => [key, normalized.findIndex(value => aliases.includes(value))]));
    if (['question', 'a', 'b', 'c', 'd', 'answer'].every(key => candidate[key] >= 0)) {
      columns = candidate;
      continue;
    }
    if (!columns) {
      const title = row.map(clean).find(Boolean);
      if (title) sectionTopic = formatTopic(title);
      continue;
    }

    const question = clean(row[columns.question]);
    if (!question) {
      const filled = row.map(clean).filter(Boolean);
      if (filled.length === 1) sectionTopic = formatTopic(filled[0]);
      continue;
    }

    const options = [row[columns.a], row[columns.b], row[columns.c], row[columns.d]].map(clean);
    const answer = clean(row[columns.answer]);
    if (!options.some(Boolean) || !answer) continue;
    sequence++;
    const topic = clean(columns.topic >= 0 ? row[columns.topic] : '') || sectionTopic || fallbackTopic;
    questions.push({ id: String(sequence), topic, question, options, answer, number: clean(columns.no >= 0 ? row[columns.no] : '') || String(sequence) });
  }
  return questions;
}

function parseCsv(text) {
  const rows = []; let row = [], cell = '', quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === ',') { row.push(cell); cell = ''; }
    else if (ch === '\n') { row.push(cell.replace(/\r$/, '')); rows.push(row); row = []; cell = ''; }
    else cell += ch;
  }
  if (cell.length || row.length) { row.push(cell.replace(/\r$/, '')); rows.push(row); }
  return rows;
}

async function parseWorkbookFile(file) {
  const fallback = file.name.replace(/\.[^.]+$/, '').replace(/\(MCQ\)/i, '').replace(/[-_]+/g, ' ').trim();
  if (file.name.toLowerCase().endsWith('.csv')) return parseRows(parseCsv(await file.text()), fallback);
  if (!window.XLSX) throw new Error('Excel support did not load. Check your internet connection and refresh.');
  const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  return parseRows(XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' }), fallback);
}

function workbookLabel(filename) {
  const base = filename.replace(/\.[^.]+$/, '').replace(/^\(MCQ\)-/i, '').replace(/\(MCQ\)/i, '').replace(/[-_\s]+$/g, '').replace(/[-_]+/g, ' ').trim();
  return `${base} MCQ`;
}

function renderHome() {
  const topics = new Map();
  const questions = state.workbooks.flatMap(workbook => workbook.questions);
  questions.forEach(question => {
    if (!topics.has(question.topic)) topics.set(question.topic, []);
    topics.get(question.topic).push(question);
  });
  byId('topic-summary').textContent = `${topics.size} topics · ${questions.length} questions`;
  state.topicEntries = [...topics].map(([topic, topicQuestions]) => ({ topic, questions: topicQuestions }));
  renderTopicCards();
}

function topicVisual(topic) {
  const name = topic.toLowerCase();
  if (/java|code|program/.test(name)) return { icon: '</>', kind: 'code' };
  if (/time|complexity|space/.test(name)) return { icon: '◷', kind: 'time' };
  if (/sieve|prime|euler|phi/.test(name)) return { icon: /euler|phi/.test(name) ? 'φ' : 'π', kind: 'math' };
  if (/binary|bit|toggle/.test(name)) return { icon: '01', kind: 'binary' };
  if (/sort|permutation/.test(name)) return { icon: '⇅', kind: 'sort' };
  if (/queen/.test(name)) return { icon: '♛', kind: 'queen' };
  if (/matrix|hourglass|array/.test(name)) return { icon: '▦', kind: 'matrix' };
  if (/palindrome|string/.test(name)) return { icon: '↔', kind: 'string' };
  if (/booth|multipli|karatsuba|product/.test(name)) return { icon: '×', kind: 'math' };
  if (/algorithm|sieve|graph|cycle/.test(name)) return { icon: '⌘', kind: 'algorithm' };
  return { icon: '✳', kind: 'general' };
}

function topicDifficulty(topic) {
  const name = topic.toLowerCase();
  if (/intro|basic|java|data type|simple|i\/o/.test(name)) return 'Beginner';
  if (/complexity|booth|karatsuba|sieve|euler|phi|queen|hamilton|palindrome|algorithm/.test(name)) return 'Advanced';
  return 'Intermediate';
}

function getTopicProgress(entry) {
  const attempted = entry.questions.filter(question => state.progress[question.id]).length;
  return { attempted, total: entry.questions.length, percent: entry.questions.length ? Math.round(attempted / entry.questions.length * 100) : 0 };
}

function renderTopicCards() {
  const grid = byId('workbook-grid'); grid.replaceChildren();
  const query = byId('topic-search').value.trim().toLowerCase();
  const entries = state.topicEntries.filter(entry => {
    const progress = getTopicProgress(entry);
    const matchesSearch = entry.topic.toLowerCase().includes(query);
    const matchesFilter = state.topicFilter === 'all' || (state.topicFilter === 'in-progress' && progress.attempted > 0 && progress.attempted < progress.total) || (state.topicFilter === 'completed' && progress.attempted === progress.total);
    return matchesSearch && matchesFilter;
  });
  if (!entries.length) {
    const empty = document.createElement('div'); empty.className = 'topic-empty-state';
    empty.textContent = query ? 'No topics match your search.' : state.topicFilter === 'completed' ? 'No completed topics yet.' : 'No topics in progress yet.';
    grid.append(empty); return;
  }
  const list = document.createElement('div'); list.className = 'home-topic-grid';
  for (const entry of entries) {
    const progress = getTopicProgress(entry);
    const visual = topicVisual(entry.topic);
    const card = document.createElement('button'); card.className = 'topic-choice'; card.title = `${entry.topic} · ${entry.questions.length} questions`; card.dataset.kind = visual.kind;
    const top = document.createElement('div'); top.className = 'topic-card-top';
    const icon = document.createElement('span'); icon.className = `topic-icon icon-${visual.kind}`; icon.setAttribute('aria-hidden', 'true'); icon.textContent = visual.icon;
    const difficulty = document.createElement('span'); difficulty.className = `difficulty-pill difficulty-${topicDifficulty(entry.topic).toLowerCase()}`; difficulty.textContent = topicDifficulty(entry.topic);
    top.append(icon, difficulty);
    const copy = document.createElement('span'); copy.className = 'topic-copy';
    const name = document.createElement('span'); name.className = 'topic-name'; name.textContent = entry.topic;
    const topicCount = document.createElement('span'); topicCount.className = 'topic-count'; topicCount.textContent = `${entry.questions.length} questions`;
    copy.append(name, topicCount);
    const progressRow = document.createElement('span'); progressRow.className = 'topic-progress-row';
    const progressLabel = document.createElement('span'); progressLabel.textContent = `${progress.attempted}/${progress.total}`;
    const progressTrack = document.createElement('span'); progressTrack.className = 'topic-progress-track';
    const progressFill = document.createElement('span'); progressFill.className = 'topic-progress-fill'; progressFill.style.width = `${progress.percent}%`;
    const arrow = document.createElement('span'); arrow.className = 'topic-card-arrow'; arrow.setAttribute('aria-hidden', 'true'); arrow.textContent = '↗';
    progressTrack.append(progressFill); progressRow.append(progressLabel, progressTrack, arrow);
    card.append(top, copy, progressRow);
    card.onclick = () => startQuiz({ label: 'All courses', questions: entry.questions }, entry.topic);
    list.append(card);
  }
  grid.append(list);
}

async function loadSourceWorkbooks() {
  try {
    const response = await fetch('/workbooks.json', { cache: 'no-store' });
    if (!response.ok) throw new Error('The deployment did not return the source file list.');
    const filenames = await response.json();
    const loaded = await Promise.all(filenames.map(async filename => {
      try {
        const responseFile = await fetch(`/source/${encodeURIComponent(filename)}`);
        if (!responseFile.ok) throw new Error('Could not read this file.');
        const blob = await responseFile.blob();
        const file = new File([blob], filename);
        const questions = (await parseWorkbookFile(file)).map(question => ({ ...question, id: `${filename}:${question.id}` }));
        if (!questions.length) throw new Error('No questions were recognized.');
        return { filename, label: workbookLabel(filename), questions };
      } catch (error) {
        return { filename, error: error.message };
      }
    }));
    state.workbooks = loaded.filter(item => item.questions);
    renderHome();
    const failures = loaded.filter(item => item.error);
    if (state.workbooks.length) {
      byId('file-hint').textContent = failures.length ? `${state.workbooks.length} files loaded. ${failures.length} file(s) could not be read.` : '';
      showView('welcome-view');
    } else {
      byId('empty-message').textContent = filenames.length ? failures.map(item => `${item.filename}: ${item.error}`).join(' ') : 'Add Excel workbooks to the source folder to see their topics here.';
      showView('empty-view');
    }
  } catch (error) {
    byId('empty-message').textContent = error.message || 'Could not load the source folder.';
    showView('empty-view');
  }
}

function isCorrect(question, optionIndex) {
  const letter = 'abcd'[optionIndex];
  const normalize = value => clean(value).toLowerCase().replace(/\s+/g, ' ').trim();
  const answer = normalize(question.answer);
  const option = normalize(question.options[optionIndex]);
  const letterMatch = answer.match(/^(?:option\s*)?([abcd])(?:$|[\s.):\-])/);
  if (letterMatch) {
    const answerText = answer.replace(/^(?:option\s*)?[abcd](?:[\s.):\-]+)?/, '').trim();
    if (!answerText || answerText === option) return letterMatch[1] === letter;
  }
  return answer === option || answer.replace(/^[abcd][.):\s-]+/, '').trim() === option.replace(/^[abcd][.):\s-]+/, '').trim();
}

function startQuiz(workbook, topic, shuffle = false) {
  state.visibleQuestions = topic ? workbook.questions.filter(question => question.topic === topic) : [...workbook.questions];
  if (shuffle) {
    for (let index = state.visibleQuestions.length - 1; index > 0; index--) {
      const swapIndex = Math.floor(Math.random() * (index + 1));
      [state.visibleQuestions[index], state.visibleQuestions[swapIndex]] = [state.visibleQuestions[swapIndex], state.visibleQuestions[index]];
    }
  }
  state.index = 0;
  state.selectedAnswers = {};
  state.finished = false;
  byId('quiz-mode-pill').textContent = state.mode.toUpperCase();
  byId('quiz-topic-label').textContent = shuffle ? 'All 3 workbooks · shuffled' : `${workbook.label} · ${topic}`;
  byId('quiz-content').classList.remove('hidden');
  byId('results-view').classList.add('hidden');
  showView('quiz-view');
  renderQuestion();
}

function renderQuestion() {
  const question = state.visibleQuestions[state.index];
  if (!question) return;
  const total = state.visibleQuestions.length;
  const selectedIndex = state.selectedAnswers[question.id];
  const answered = selectedIndex !== undefined;
  const selectedIsCorrect = answered && isCorrect(question, selectedIndex);

  byId('question-number').textContent = String(state.index + 1).padStart(2, '0');
  byId('question-total').textContent = String(total).padStart(2, '0');
  byId('progress-fill').style.width = `${((state.index + 1) / total) * 100}%`;
  byId('question-topic').textContent = question.topic.toUpperCase();
  byId('question-text').textContent = question.question;
  const list = byId('options-list'); list.replaceChildren();

  question.options.forEach((value, index) => {
    if (!value) return;
    const option = document.createElement('button');
    option.type = 'button'; option.className = 'option'; option.dataset.optionIndex = String(index);
    const letter = document.createElement('span'); letter.className = 'option-letter'; letter.textContent = 'ABCD'[index];
    const text = document.createElement('span'); text.className = 'option-text'; text.textContent = value;
    option.append(letter, text);
    const correct = isCorrect(question, index);
    if (state.mode === 'learn' && correct) option.classList.add('correct');
    if (state.mode === 'practice' && answered) {
      if (index === selectedIndex) option.classList.add(correct ? 'selected-correct' : 'selected-wrong');
      if (index !== selectedIndex && correct) option.classList.add('revealed-correct');
    }
    option.setAttribute('aria-pressed', String(selectedIndex === index));
    option.disabled = state.mode === 'learn' || answered;
    option.addEventListener('click', () => {
      if (state.mode !== 'practice' || state.selectedAnswers[question.id] !== undefined) return;
      state.selectedAnswers[question.id] = index;
      state.progress[question.id] = true;
      saveProgress();
      renderQuestion();
    });
    list.append(option);
  });

  if (state.mode === 'learn') byId('answer-note').textContent = `Correct answer: ${question.answer}`;
  else if (!answered) byId('answer-note').textContent = 'Choose one answer. Your first choice is final.';
  else if (selectedIsCorrect) byId('answer-note').textContent = 'Correct! Nice work.';
  else byId('answer-note').textContent = 'The correct answer is highlighted in green.';

  byId('previous-question').disabled = state.index === 0;
  const isLast = state.index === total - 1;
  const next = byId('next-question');
  next.textContent = isLast && state.mode === 'practice' ? '✓' : '→';
  next.setAttribute('aria-label', isLast && state.mode === 'practice' ? 'Finish practice and see score' : 'Next question');
  next.disabled = state.mode === 'practice' ? !answered : isLast;
}

function finishPractice() {
  const total = state.visibleQuestions.length;
  const correct = state.visibleQuestions.reduce((score, question) => score + (state.selectedAnswers[question.id] !== undefined && isCorrect(question, state.selectedAnswers[question.id]) ? 1 : 0), 0);
  const percent = total ? Math.round(correct / total * 100) : 0;
  byId('result-title').textContent = percent >= 80 ? 'Excellent work.' : percent >= 50 ? 'Good progress.' : 'Keep practicing.';
  byId('result-score').textContent = `You got ${correct} out of ${total} correct · ${percent}%`;
  byId('score-fill').style.width = `${percent}%`;
  byId('quiz-content').classList.add('hidden');
  byId('results-view').classList.remove('hidden');
}

function updateMode(mode) {
  state.mode = mode;
  document.querySelectorAll('.mode-toggle-button').forEach(button => {
    const active = button.dataset.mode === mode;
    button.classList.toggle('active', active);
    button.setAttribute('aria-pressed', String(active));
  });
  byId('mode-description').textContent = mode === 'practice' ? 'Choose one answer. It locks after your first pick.' : 'See the correct answer highlighted as you go.';
}

function setTheme(theme) {
  document.documentElement.dataset.theme = theme;
  const light = theme === 'light';
  const blue = theme === 'blue';
  byId('theme-toggle').textContent = light ? '☾' : blue ? '◉' : '☼';
  byId('theme-toggle').title = light ? 'Switch to dark theme' : blue ? 'Switch to light theme' : 'Switch to blue and black theme';
  byId('theme-toggle').setAttribute('aria-label', byId('theme-toggle').title);
  document.querySelector('meta[name="theme-color"]').content = light ? '#f6f7f4' : blue ? '#070b12' : '#171d19';
}

document.querySelectorAll('.mode-toggle-button').forEach(button => button.addEventListener('click', () => updateMode(button.dataset.mode)));
byId('all-topics-button').onclick = () => {
  const questions = state.workbooks.flatMap(workbook => workbook.questions);
  const totalWorkbookCount = state.workbooks.length;
  startQuiz({ label: `All ${totalWorkbookCount} workbooks`, questions }, null, true);
};
byId('topic-search').addEventListener('input', renderTopicCards);
document.querySelectorAll('.filter-tab').forEach(button => button.addEventListener('click', () => {
  state.topicFilter = button.dataset.filter;
  document.querySelectorAll('.filter-tab').forEach(tab => {
    const active = tab === button;
    tab.classList.toggle('active', active);
    tab.setAttribute('aria-pressed', String(active));
  });
  renderTopicCards();
}));
byId('back-to-topics').onclick = () => { renderTopicCards(); showView('welcome-view'); };
byId('result-home').onclick = () => { renderTopicCards(); showView('welcome-view'); };
byId('restart-quiz').onclick = () => { state.index = 0; state.selectedAnswers = {}; byId('quiz-content').classList.remove('hidden'); byId('results-view').classList.add('hidden'); renderQuestion(); };
byId('previous-question').onclick = () => { if (state.index > 0) { state.index--; renderQuestion(); } };
byId('next-question').onclick = () => {
  if (state.index === state.visibleQuestions.length - 1 && state.mode === 'practice') { finishPractice(); return; }
  if (state.index < state.visibleQuestions.length - 1) { state.index++; renderQuestion(); }
};
document.addEventListener('keydown', event => {
  if (byId('quiz-view').classList.contains('hidden')) return;
  if (event.key === 'ArrowRight') byId('next-question').click();
  if (event.key === 'ArrowLeft') byId('previous-question').click();
});
byId('empty-back').onclick = event => { event.preventDefault(); showView('welcome-view'); };
byId('brand-home').onclick = event => { event.preventDefault(); showView('welcome-view'); };
setTheme(['light', 'blue'].includes(localStorage.getItem('quizroom-theme')) ? localStorage.getItem('quizroom-theme') : 'dark');
byId('theme-toggle').onclick = () => {
  const current = document.documentElement.dataset.theme;
  const theme = current === 'dark' ? 'blue' : current === 'blue' ? 'light' : 'dark';
  localStorage.setItem('quizroom-theme', theme); setTheme(theme);
};

loadSourceWorkbooks();
