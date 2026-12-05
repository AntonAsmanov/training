import { googleClientId, googlePickerApiKey, googleCloudProjectNumber } from './config.mjs?v=4';
import { confirmSpreadsheet } from './picker.mjs';
import { parseLink, readJournal, nextWeekRequests, cellUpdate } from './sheet.mjs?v=5';

const el = (id) => document.getElementById(id);
const saved = (key) => {
  try { return localStorage.getItem(`training.${key}`) ?? ''; } catch { return ''; }
};
const remember = (key, value) => {
  try { localStorage.setItem(`training.${key}`, value); } catch {}
};
const scope = 'https://www.googleapis.com/auth/drive.file';
let access = null;
let current = null;
let weekCol;
let dayRow;
let busy = false;
let dirty = false;
const openGuides = new Set();

el('sheet-url').value = saved('url');

function message(value, error = false) {
  el('notice').textContent = value;
  el('notice').hidden = !value;
  el('notice').classList.toggle('error', error);
}

async function run(task, progress) {
  if (busy) return;
  busy = true;
  el('journal').setAttribute('aria-busy', 'true');
  refreshControls();
  if (progress) message(progress);
  try { await task(); }
  catch (error) { message(error.message || 'Не удалось выполнить запрос.', true); }
  finally {
    busy = false;
    el('journal').setAttribute('aria-busy', 'false');
    refreshControls();
  }
}

function refreshControls() {
  for (const id of ['change', 'week', 'day', 'refresh', 'add-week', 'sign-in', 'cancel']) el(id).disabled = busy;
  for (const input of el('exercises').querySelectorAll('input, select')) input.disabled = busy;
  el('save').disabled = busy || !dirty;
  el('draft-status').textContent = dirty ? 'Есть несохранённые изменения' : 'Результаты сохранены';
}

function authorize() {
  if (!/^[\w-]+\.apps\.googleusercontent\.com$/.test(googleClientId) ||
      !googlePickerApiKey || !/^\d+$/.test(googleCloudProjectNumber)) {
    throw new Error('Вход через Google пока не настроен. Обратитесь к владельцу сайта.');
  }
  if (!globalThis.google?.accounts?.oauth2) throw new Error('Сервис входа Google ещё не загрузился. Попробуйте снова.');
  return new Promise((resolve, reject) => {
    const fail = (label) => reject(new Error(label));
    const client = google.accounts.oauth2.initTokenClient({
      client_id: googleClientId,
      scope,
      include_granted_scopes: false,
      callback(result) {
        if (!result.access_token || !google.accounts.oauth2.hasGrantedAllScopes(result, scope)) {
          fail('Google не предоставил доступ к таблицам. Попробуйте подключиться снова.');
          return;
        }
        resolve({ token: result.access_token, expires: Date.now() + (Number(result.expires_in) - 15) * 1000 });
      },
      error_callback() { fail('Окно входа Google закрылось или было заблокировано браузером.'); },
    });
    client.requestAccessToken({ prompt: 'select_account' });
  });
}

async function api(id, suffix = '', options = {}) {
  const isWrite = suffix === ':batchUpdate';
  if (!access || access.expires < Date.now()) {
    access = null;
    showConnection(false);
    throw new Error('Сеанс Google истёк. Подключите таблицу снова.');
  }
  let response;
  try {
    response = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${id}${suffix}`, {
      ...options,
      headers: { Authorization: `Bearer ${access.token}`, ...(options.body ? { 'Content-Type': 'application/json' } : {}) },
      cache: 'no-store',
    });
  } catch {
    throw new Error(isWrite ? 'Связь прервалась. Обновите журнал, чтобы узнать, сохранились ли изменения.' : 'Google Таблицы недоступны. Проверьте соединение.');
  }
  if (response.status === 401) {
    access = null;
    showConnection(false);
    throw new Error('Сеанс Google истёк. Подключите таблицу снова.');
  }
  if (response.status === 404) {
    throw Object.assign(new Error('Файл не найден. Проверьте ссылку и доступ к таблице.'), { fileAccessRequired: true });
  }
  const payload = await response.json();
  if (!response.ok) {
    if (response.status === 403 && payload.error?.details?.some(item => item.reason === 'SERVICE_DISABLED')) {
      throw new Error('В проекте Google Cloud нужно включить Google Sheets API.');
    }
    if (response.status === 403) {
      throw Object.assign(new Error('У выбранного аккаунта Google нет необходимых прав на файл.'), { fileAccessRequired: true });
    }
    if (response.status === 429) throw new Error('Слишком много запросов к Google. Повторите чуть позже.');
    if (isWrite && response.status >= 500) throw new Error('Google не подтвердил запись. Обновите журнал перед повтором.');
    throw new Error(payload.error?.message || 'Google Таблицы вернули ошибку.');
  }
  return payload;
}

async function load(ref) {
  const meta = await api(ref.id);
  const tabs = (meta.sheets ?? []).filter(tab => tab.properties.sheetType === 'GRID');
  const targets = ref.gid === null ? tabs : tabs.filter(tab => tab.properties.sheetId === ref.gid);
  if (!targets.length) throw new Error('Лист по указанной ссылке не найден.');
  let layoutError;
  for (const { properties: tab } of targets) {
    const data = await api(ref.id, ':getByDataFilter', {
      method: 'POST',
      body: JSON.stringify({
        dataFilters: [{ gridRange: { sheetId: tab.sheetId } }],
        includeGridData: true,
      }),
    });
    const sheet = data.sheets?.find(entry => entry.properties.sheetId === tab.sheetId);
    if (!sheet) continue;
    try {
      return { ref, title: meta.properties.title, journal: readJournal(sheet) };
    } catch (error) { layoutError = error; }
  }
  throw layoutError ?? new Error('На листах файла не найден журнал тренировок.');
}

async function connectSpreadsheet(ref) {
  try {
    return await load(ref);
  } catch (error) {
    if (!error.fileAccessRequired) throw error;
    message('Подтвердите доступ к таблице в окне Google.');
    await confirmSpreadsheet({
      id: ref.id,
      token: access.token,
      apiKey: googlePickerApiKey,
      projectNumber: googleCloudProjectNumber,
    });
    message('Загружаю таблицу…');
    return load(ref);
  }
}

function showConnection(hideJournal) {
  el('connection').hidden = false;
  el('cancel').hidden = !current;
  if (hideJournal) el('journal').hidden = true;
}

function canDiscard() {
  return !dirty || confirm('Отменить несохранённые изменения?');
}

function pickOptions(select, items, key, label, selected) {
  select.replaceChildren(...items.map(item => new Option(label(item), key(item))));
  select.value = selected;
}

function render() {
  const { ref, title, journal } = current;
  const week = journal.weeks.find(item => item.col === weekCol) ?? journal.weeks.at(-1);
  const previousWeek = journal.weeks[journal.weeks.indexOf(week) - 1];
  const day = journal.days.find(item => item.titleRow === dayRow) ?? journal.days.find(item => item.exercises.length) ?? journal.days[0];
  weekCol = week.col;
  dayRow = day.titleRow;
  pickOptions(el('week'), journal.weeks, item => item.col, item => `Неделя ${item.number}`, weekCol);
  pickOptions(el('day'), journal.days, item => item.titleRow, item => item.title, dayRow);
  el('source').textContent = title;
  el('source').href = `https://docs.google.com/spreadsheets/d/${ref.id}/edit#gid=${journal.properties.sheetId}`;
  el('day-title').textContent = day.title;
  el('week-label').textContent = `Неделя ${week.number}`;
  el('week-label').style.setProperty('--week-color', week.color || 'var(--accent)');
  el('exercises').replaceChildren();
  for (const exercise of day.exercises) renderExercise(journal, week, previousWeek, exercise);
  if (!day.exercises.length) {
    const empty = document.createElement('p');
    empty.className = 'card';
    empty.textContent = 'На этот день в таблице пока нет упражнений.';
    el('exercises').append(empty);
  }
  el('journal').hidden = false;
  el('change').hidden = false;
  el('save-bar').hidden = !day.exercises.length;
  dirty = false;
  refreshControls();
}

function resultText(cell) {
  return cell?.formattedValue ?? Object.values(cell?.userEnteredValue ?? {})[0]?.toString() ?? '';
}

function renderPreviousSet(journal, week, row, set) {
  const start = week.col + set * 3;
  const values = ['Вес', 'Повторы', 'Боль в суставах'].map((label, offset) => {
    const value = resultText(journal.cell(row, start + offset)).trim();
    return value === '' ? '' : `${label}: ${value}`;
  }).filter(Boolean);
  const previous = document.createElement('p');
  previous.className = 'previous-set';
  const label = document.createElement('strong');
  label.textContent = `Прошлая неделя · ${week.number}`;
  previous.append(label, document.createTextNode(` ${values.join(' · ') || 'Нет записей'}`));
  return previous;
}

function createExerciseGuide(exercise) {
  const { row, name, technique, cues, videoUrl } = exercise;
  if (!technique && !cues && !videoUrl) return null;
  const key = `${row}:${name}`;
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'secondary guide-toggle';
  button.textContent = 'Подсказки';
  button.setAttribute('aria-label', `Подсказки к упражнению «${name}»`);
  const panel = document.createElement('div');
  panel.className = 'exercise-guide';
  panel.id = `exercise-guide-${row}`;
  button.setAttribute('aria-controls', panel.id);
  for (const [label, value] of [['Техника', technique], ['Подсказки', cues]]) {
    if (!value) continue;
    const section = document.createElement('section');
    const title = document.createElement('h4');
    title.textContent = label;
    const description = document.createElement('p');
    description.textContent = value;
    section.append(title, description);
    panel.append(section);
  }
  if (videoUrl) {
    const link = document.createElement('a');
    link.className = 'guide-video';
    link.href = videoUrl;
    link.target = '_blank';
    link.rel = 'noopener noreferrer';
    link.textContent = 'Смотреть видео';
    panel.append(link);
  }
  const show = (expanded) => {
    button.setAttribute('aria-expanded', String(expanded));
    panel.hidden = !expanded;
  };
  show(openGuides.has(key));
  button.addEventListener('click', () => {
    if (panel.hidden) openGuides.add(key);
    else openGuides.delete(key);
    show(openGuides.has(key));
  });
  return { button, panel };
}

function renderExercise(journal, week, previousWeek, exercise) {
  const card = document.createElement('article');
  card.className = 'card exercise';
  const header = document.createElement('div');
  header.className = 'exercise-heading';
  const heading = document.createElement('h3');
  heading.textContent = exercise.name;
  header.append(heading);
  const guide = createExerciseGuide(exercise);
  if (guide) header.append(guide.button);
  const plan = document.createElement('p');
  plan.className = 'plan';
  plan.textContent = [
    exercise.planSets && `Подходы: ${exercise.planSets}`,
    exercise.reps && `Повторы: ${exercise.reps}`,
    exercise.rest && `Отдых: ${exercise.rest}`,
  ].filter(Boolean).join(' · ');
  const sets = document.createElement('div');
  sets.className = 'sets';
  const capacity = week.width / 3;
  for (let set = 0; set < capacity; set++) {
    const base = week.col + set * 3;
    if (exercise.sets !== null && set >= exercise.sets &&
        ![0, 1, 2].some(offset => journal.cell(exercise.row, base + offset)?.userEnteredValue)) continue;
    const group = document.createElement('fieldset');
    const title = document.createElement('legend');
    title.textContent = `Подход ${set + 1}`;
    const fields = document.createElement('div');
    fields.className = 'fields';
    ['Вес', 'Повторения', 'Боль в суставах'].forEach((name, offset) => {
      const col = base + offset;
      const cell = journal.cell(exercise.row, col);
      const formula = cell?.userEnteredValue?.formulaValue;
      const initial = resultText(cell);
      const choices = cell?.dataValidation?.condition;
      const label = document.createElement('label');
      label.textContent = name;
      const field = document.createElement(choices?.type === 'ONE_OF_LIST' ? 'select' : 'input');
      field.setAttribute('aria-label', `${exercise.name}, подход ${set + 1}, ${name}`);
      if (field.tagName === 'SELECT') {
        const values = choices.values.map(value => value.userEnteredValue);
        if (initial && !values.includes(initial)) values.push(initial);
        field.append(new Option('—', ''), ...values.map(value => new Option(value, value)));
      } else {
        field.placeholder = '—';
        field.inputMode = offset === 0 ? 'decimal' : offset === 1 ? 'numeric' : 'text';
        field.readOnly = Boolean(formula);
      }
      field.value = initial;
      field.dataset.initial = field.value;
      field.dataset.row = exercise.row;
      field.dataset.col = col;
      field.dataset.exercise = exercise.name;
      label.append(field);
      fields.append(label);
    });
    group.append(title, fields);
    if (previousWeek) group.append(renderPreviousSet(journal, previousWeek, exercise.row, set));
    sets.append(group);
  }
  card.append(header, plan);
  if (guide) card.append(guide.panel);
  card.append(sets);
  el('exercises').append(card);
}

const changedFields = () => [...el('exercises').querySelectorAll('input, select')].filter(field => field.value !== field.dataset.initial);

function enteredValue(field) {
  const value = field.value.trim();
  if (!value) return undefined;
  if (field.tagName !== 'SELECT' && /^[-+]?(?:\d+[.,]?\d*|[.,]\d+)$/.test(value)) {
    const numberValue = Number(value.replace(',', '.'));
    if (Number.isFinite(numberValue)) return { numberValue };
  }
  return { stringValue: value };
}

async function saveResults() {
  const fields = changedFields();
  if (!fields.length) return;
  const target = { ...current.ref, gid: current.journal.properties.sheetId };
  const fresh = await load(target);
  const day = fresh.journal.days.find(item => item.titleRow === dayRow);
  const week = fresh.journal.weeks.find(item => item.col === weekCol);
  const oldWeek = current.journal.weeks.find(item => item.col === weekCol);
  if (!day || !week || week.number !== oldWeek.number) throw new Error('Структура журнала изменилась. Обновите страницу перед сохранением.');
  const requests = fields.map(field => {
    const row = Number(field.dataset.row);
    const col = Number(field.dataset.col);
    const exercise = day.exercises.find(item => item.row === row);
    const cell = fresh.journal.cell(row, col);
    const previous = current.journal.cell(row, col);
    if (exercise?.name !== field.dataset.exercise || col >= week.col + week.width ||
        cell?.userEnteredValue?.formulaValue || JSON.stringify(cell?.userEnteredValue) !== JSON.stringify(previous?.userEnteredValue)) {
      throw new Error('Упражнение или результат изменились в таблице. Обновите журнал и сверьте данные.');
    }
    return cellUpdate(fresh.journal.properties.sheetId, row, col, enteredValue(field));
  });
  await write(target.id, requests);
  // A completed write and a failed readback are different outcomes.
  dirty = false;
  try {
    current = await load(target);
    render();
    message('Результаты сохранены.');
  } catch {
    for (const field of fields) field.dataset.initial = field.value;
    message('Результаты сохранены. Нажмите «Обновить», чтобы перечитать таблицу.');
  }
}

const write = (id, requests) => api(id, ':batchUpdate', { method: 'POST', body: JSON.stringify({ requests }) });

async function addWeek() {
  const target = { ...current.ref, gid: current.journal.properties.sheetId };
  const expected = current.journal.weeks.at(-1);
  const append = async () => {
    const fresh = await load(target);
    const actual = fresh.journal.weeks.at(-1);
    if (expected.col !== actual.col || expected.number !== actual.number) {
      current = fresh;
      render();
      throw new Error('Недели в таблице изменились. Список обновлён.');
    }
    const { requests, col, number } = nextWeekRequests(fresh.journal);
    await write(target.id, requests);
    try {
      current = await load(target);
      weekCol = col;
      render();
      message(`Добавлена неделя ${number}.`);
    } catch {
      message(`Неделя ${number} записана в таблицу. Нажмите «Обновить», чтобы открыть её.`);
    }
  };
  if (navigator.locks) await navigator.locks.request(`training-week:${target.id}:${target.gid}`, append);
  else await append();
}

el('connect').addEventListener('submit', event => {
  event.preventDefault();
  run(async () => {
    const ref = parseLink(el('sheet-url').value);
    if (!access || access.expires < Date.now()) access = await authorize();
    const previousId = current?.ref.id;
    const previousTab = current?.journal.properties.sheetId;
    const next = await connectSpreadsheet(ref);
    if (previousId === ref.id && previousTab === next.journal.properties.sheetId && dirty) {
      el('connection').hidden = true;
      message('Доступ к Google Таблицам восстановлен.');
      return;
    }
    if (previousId !== ref.id || previousTab !== next.journal.properties.sheetId) openGuides.clear();
    current = next;
    weekCol = undefined;
    dayRow = undefined;
    remember('url', el('sheet-url').value.trim());
    el('connection').hidden = true;
    render();
    message('');
  }, 'Подключаю таблицу…');
});

el('change').addEventListener('click', () => {
  if (!canDiscard()) return;
  if (dirty) render();
  showConnection(true);
  el('change').hidden = true;
  el('sheet-url').focus();
  message('');
});

el('cancel').addEventListener('click', () => {
  el('connection').hidden = true;
  el('journal').hidden = false;
  el('change').hidden = false;
  message('');
});

for (const id of ['week', 'day']) {
  el(id).addEventListener('change', () => {
    const select = el(id);
    if (!canDiscard()) {
      select.value = id === 'week' ? weekCol : dayRow;
      return;
    }
    if (id === 'week') weekCol = Number(select.value);
    else dayRow = Number(select.value);
    render();
    message('');
  });
}

el('results').addEventListener('input', () => {
  dirty = changedFields().length > 0;
  refreshControls();
});
el('results').addEventListener('submit', event => {
  event.preventDefault();
  run(saveResults, 'Сохраняю результаты…');
});

async function refresh() {
  const target = { ...current.ref, gid: current.journal.properties.sheetId };
  current = await load(target);
  render();
  message('');
}

el('refresh').addEventListener('click', () => {
  if (canDiscard()) run(refresh, 'Обновляю журнал…');
});
el('add-week').addEventListener('click', () => {
  if (dirty) {
    message('Сохраните результаты перед добавлением недели.', true);
    return;
  }
  run(addWeek, 'Добавляю неделю…');
});
setInterval(() => {
  if (current && access && !dirty && !document.hidden && el('connection').hidden) run(refresh);
}, 45000);
window.addEventListener('beforeunload', event => {
  if (dirty) event.preventDefault();
});
refreshControls();
