const weekPattern = /недел[яюи]\s*(\d+)/iu;
const text = (cell) => cell?.formattedValue ?? Object.values(cell?.effectiveValue ?? cell?.userEnteredValue ?? {})[0]?.toString() ?? '';

function videoLink(cell) {
  try {
    const url = new URL((cell?.hyperlink || text(cell)).trim());
    return ['https:', 'http:'].includes(url.protocol) ? url.href : '';
  } catch {
    return '';
  }
}

export function parseLink(input) {
  let url;
  try { url = new URL(input.trim()); } catch {}
  const id = url?.pathname.match(/^\/spreadsheets\/d\/([\w-]+)(?:\/|$)/)?.[1];
  if (url?.origin !== 'https://docs.google.com' || !id) {
    throw new Error('Вставьте ссылку на файл Google Таблиц.');
  }
  const gid = new URLSearchParams(url.hash.slice(1)).get('gid') ?? url.searchParams.get('gid');
  if (gid !== null && !/^\d+$/.test(gid)) throw new Error('В ссылке указан неверный номер листа.');
  return { id, gid: gid === null ? null : Number(gid) };
}

export function paint(format) {
  const styles = [format?.borders?.top, format?.borders?.left, format?.borders?.bottom, format?.borders?.right];
  for (const style of [...styles, { colorStyle: format?.backgroundColorStyle, color: format?.backgroundColor }]) {
    const color = style?.colorStyle?.rgbColor ?? style?.color;
    if (!color) continue;
    const rgb = [color.red, color.green, color.blue].map(channel => Math.round(255 * (channel ?? 0)));
    if (Math.max(...rgb) - Math.min(...rgb) > 20) return `rgb(${rgb.join(', ')})`;
  }
  return '';
}

export function readJournal(data) {
  const { properties, merges = [] } = data;
  const grid = data.data?.[0] ?? {};
  const rows = grid.rowData ?? [];
  const cell = (row, col) => rows[row]?.values?.[col];
  const at = (row, col) => text(cell(row, col)).trim();
  const headings = rows.flatMap((entry, row) => {
    const exerciseCol = entry.values?.findIndex(value => /^упражнени[ея]$/iu.test(text(value).trim()));
    if (!(exerciseCol >= 0)) return [];
    const titleRow = row - 1;
    const weeks = (rows[titleRow]?.values ?? []).flatMap((value, col) => {
      const match = text(value).match(weekPattern);
      if (col <= exerciseCol || !match || !/1\s*подход/iu.test(at(row, col))) return [];
      const merge = merges.find(item => item.startRowIndex === titleRow && item.startColumnIndex === col);
      return [{ col, number: Number(match[1]), width: merge?.endColumnIndex - col || 0 }];
    });
    return weeks.length ? [{ row, titleRow, exerciseCol, weeks }] : [];
  });
  const first = headings[0];
  if (!first) throw new Error('На листе не найден журнал с колонкой «Упражнение» и блоками «Неделя».');
  const weeks = first.weeks.map((week, index) => {
    const next = first.weeks[index + 1];
    const width = week.width || (next ? next.col - week.col : first.weeks[0].width || first.weeks[1]?.col - first.weeks[0].col);
    if (!width || width % 3 || (next && next.col !== week.col + width)) throw new Error('Проверьте границы блоков недель на листе.');
    const header = cell(first.row, week.col);
    return { ...week, width, color: paint(header?.effectiveFormat ?? header?.userEnteredFormat) };
  });
  if (weeks.some(week => week.width !== weeks[0].width)) throw new Error('Блоки недель должны иметь одинаковую ширину.');
  const days = headings.map((heading, index) => {
    const { titleRow, row, exerciseCol } = heading;
    if (heading.weeks.length !== weeks.length || weeks.some((week, i) => heading.weeks[i].col !== week.col)) {
      throw new Error('Проверьте, что блоки недель выровнены во всех тренировках.');
    }
    const findGuideColumn = (pattern) => rows[row].values.findIndex((value, column) =>
      column > exerciseCol && column < weeks[0].col && pattern.test(text(value).trim()));
    const techniqueCol = findGuideColumn(/^техника(?:[\s:]|$)/iu);
    const cuesCol = findGuideColumn(/^подсказк/iu);
    const videoCol = findGuideColumn(/^(?:видео(?:\s|$)|ссылка\s+на\s+видео)/iu);
    const nextTitle = headings[index + 1]?.titleRow ?? rows.length;
    let endRow = row + 1;
    while (endRow < nextTitle && !/^замечани/iu.test(at(endRow, 0)) && !/^замечани/iu.test(at(endRow, weeks[0].col))) endRow++;
    const exercises = [];
    for (let exerciseRow = row + 1; exerciseRow < endRow; exerciseRow++) {
      const name = at(exerciseRow, exerciseCol);
      if (!name) continue;
      const planSets = at(exerciseRow, exerciseCol + 1);
      exercises.push({
        row: exerciseRow, name, order: at(exerciseRow, exerciseCol - 1), planSets,
        reps: at(exerciseRow, exerciseCol + 2), rest: at(exerciseRow, exerciseCol + 8),
        sets: /^\d+$/.test(planSets) && Number(planSets) > 0 ? Number(planSets) : null,
        technique: at(exerciseRow, techniqueCol),
        cues: at(exerciseRow, cuesCol),
        videoUrl: videoLink(cell(exerciseRow, videoCol)),
      });
    }
    return { titleRow, headerRow: row, endRow, exercises, title: at(titleRow, exerciseCol - 1) || at(titleRow, 0) || `Тренировка ${index + 1}` };
  });
  const lastDay = days.at(-1);
  const lastWeek = weeks.at(-1);
  const notes = (merge) => merge.startRowIndex === lastDay.endRow && merge.startColumnIndex === lastWeek.col;
  const endRow = merges.find(notes)?.endRowIndex ?? Math.min(rows.length, lastDay.endRow + 1);
  return { properties, merges, grid, days, weeks, cell, endRow };
}

function range(sheetId, startRowIndex, endRowIndex, startColumnIndex, endColumnIndex) {
  return { sheetId, startRowIndex, endRowIndex, startColumnIndex, endColumnIndex };
}

export function cellUpdate(sheetId, rowIndex, columnIndex, userEnteredValue) {
  return { updateCells: {
    start: { sheetId, rowIndex, columnIndex },
    rows: [{ values: [userEnteredValue === undefined ? {} : { userEnteredValue }] }],
    fields: 'userEnteredValue',
  } };
}

export function nextWeekRequests(journal) {
  const { weeks, days, properties, merges, grid, cell, endRow } = journal;
  const { sheetId, gridProperties } = properties;
  const last = weeks.at(-1);
  const col = last.col + last.width;
  const endCol = col + last.width;
  const number = last.number + 1;
  const startRow = days[0].titleRow;
  const colors = weeks.map(week => week.color);
  const cycle = colors.findIndex((_, index) => index > 0 &&
    colors.slice(index).every((color, offset) => color === colors[offset]));
  const template = weeks[cycle > 0 ? weeks.length % cycle : 0];
  const source = range(sheetId, startRow, endRow, template.col, template.col + template.width);
  const destination = range(sheetId, startRow, endRow, col, endCol);
  const requests = [];
  const occupied = (grid.rowData ?? []).some(row => row.values?.slice(col, endCol).some(value => value.userEnteredValue)) ||
    merges.some(merge => merge.endColumnIndex > col && merge.startColumnIndex < endCol &&
      merge.endRowIndex > startRow && merge.startRowIndex < endRow);
  const existingCount = gridProperties.columnCount;
  if (occupied && col < existingCount) {
    // Expand first so the insertion range is valid even at the right edge.
    if (endCol > existingCount) requests.push({ appendDimension: { sheetId, dimension: 'COLUMNS', length: endCol - existingCount } });
    requests.push({ insertDimension: { range: { sheetId, dimension: 'COLUMNS', startIndex: col, endIndex: endCol }, inheritFromBefore: true } });
  } else if (endCol > existingCount) {
    requests.push({ appendDimension: { sheetId, dimension: 'COLUMNS', length: endCol - existingCount } });
  }
  for (const pasteType of ['PASTE_FORMAT', 'PASTE_DATA_VALIDATION']) {
    requests.push({ copyPaste: { source, destination, pasteType, pasteOrientation: 'NORMAL' } });
  }
  for (const merge of merges) {
    if (merge.startColumnIndex < source.startColumnIndex || merge.endColumnIndex > source.endColumnIndex ||
        merge.startRowIndex < startRow || merge.endRowIndex > endRow) continue;
    const offset = col - template.col;
    requests.push({ mergeCells: {
      range: range(sheetId, merge.startRowIndex, merge.endRowIndex, merge.startColumnIndex + offset, merge.endColumnIndex + offset),
      mergeType: 'MERGE_ALL',
    } });
  }
  for (let offset = 0; offset < last.width; offset++) {
    const pixelSize = grid.columnMetadata?.[template.col + offset]?.pixelSize;
    if (pixelSize) requests.push({ updateDimensionProperties: {
      range: { sheetId, dimension: 'COLUMNS', startIndex: col + offset, endIndex: col + offset + 1 },
      properties: { pixelSize }, fields: 'pixelSize',
    } });
  }
  for (const day of days) {
    requests.push(cellUpdate(sheetId, day.titleRow, col, { stringValue: `Неделя ${number}.` }));
    for (let offset = 0; offset < last.width; offset++) {
      requests.push(cellUpdate(sheetId, day.headerRow, col + offset, { stringValue: text(cell(day.headerRow, last.col + offset)) }));
    }
    if (/^замечани/iu.test(text(cell(day.endRow, last.col)).trim())) {
      requests.push(cellUpdate(sheetId, day.endRow, col, { stringValue: 'Замечания по тренировке' }));
    }
  }
  // A duplicate ID makes the entire batch fail if another tab or device added this week.
  const metadataKey = 'training.journal.week';
  const metadataValue = `${sheetId}:${col}:${number}`;
  let hash = 2166136261;
  for (const char of `${metadataKey}:${metadataValue}`) hash = Math.imul(hash ^ char.charCodeAt(0), 16777619);
  requests.push({ createDeveloperMetadata: { developerMetadata: {
    metadataId: (hash >>> 1) || 1,
    metadataKey, metadataValue,
    visibility: 'DOCUMENT',
    location: { dimensionRange: { sheetId, dimension: 'COLUMNS', startIndex: col, endIndex: col + 1 } },
  } } });
  return { requests, number, col };
}
