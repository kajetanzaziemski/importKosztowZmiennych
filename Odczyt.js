/**
 * Odczyt danych źródłowych, zapis do "Dane zebrane" i harmonogram.
 *
 * Daty planowane są przechowywane jako czas lokalny arkusza w formacie
 * "yyyy-MM-ddTHH:mm".
 */
var TARGET_SHEET_NAME = 'Dane zebrane';
var TARGET_HEADERS = ['Okres', 'Indeks asortymentu', 'Wartość'];
var LOG_SHEET_NAME = 'Dziennik zbierania danych';
var LOG_HEADERS = ['Data', 'Próba', 'Okres', 'Informacje'];
var TRIGGER_HANDLER = 'runScheduledRead';
var STATE_KEY = 'importState';

/** Funkcja uruchamiana przez wyzwalacz czasowy. */
function runScheduledRead(e) {
  withLock_(function () {
    var state = loadState_();
    // Wyzwalacz nieaktualny (np. założony przez innego użytkownika, a potem
    // wyłączony lub zastąpiony) tylko się usuwa.
    if (!state.enabled || !e || e.triggerUid !== state.triggerUid) {
      if (e) deleteTriggers_(e.triggerUid);
      return;
    }

    var planned = state.plannedAt;
    var period = planned.slice(0, 7);
    var day = parseWallTime_(state.firstAttempt).day;
    // numer kolejnej automatycznej próby dla tego okresu
    state.attempt = state.attemptPeriod === period ? state.attempt + 1 : 1;
    state.attemptPeriod = period;
    var attemptLabel = state.attempt === 1 ? 'Pierwsza' : state.attempt;

    var startedAt = new Date();
    var next;
    try {
      var result = importPeriod_(state, period, false);
      next = nextMonthAttempt_(planned, day);
      state.lastResult = describeNow_() + ': okres ' + period + ', dodano ' + result.added + '.';
      appendLog_(startedAt, attemptLabel, period, 'OK');
    } catch (error) {
      next = retryAttempt_(planned);
      var givingUp = next.slice(0, 7) !== period;
      if (givingUp) next = nextMonthAttempt_(planned, day);
      state.lastResult = describeNow_() + ': okres ' + period + ', błąd: ' + error.message +
        (givingUp ? ' Rezygnacja z tego okresu.' : '');
      appendLog_(startedAt, attemptLabel, period, error.message);
    }
    scheduleAttempt_(state, next);
  });
}

/**
 * Odczytuje źródło i zapisuje je dla okresu "yyyy-MM".
 * Rzuca wyjątek, gdy źródła nie da się odczytać lub jest puste.
 * upsert = true: wpisy o tym samym okresie i indeksie są aktualizowane.
 */
function importPeriod_(state, period, upsert) {
  var rows = readSource_(state.keysRange, state.valuesRange);
  return writeRows_(period, rows, upsert);
}

function getSourceRanges_(keysAddress, valuesAddress) {
  var keys = getOneColumnRange_(keysAddress, 'Zakres indeksów');
  var values = getOneColumnRange_(valuesAddress, 'Zakres wartości');
  if (keys.getNumRows() !== values.getNumRows()) {
    throw new Error('Zakresy muszą mieć ten sam rozmiar (' + keys.getNumRows() +
      ' i ' + values.getNumRows() + ' wierszy).');
  }
  return { keys: keys, values: values };
}

function getOneColumnRange_(address, label) {
  if (!address) throw new Error(label + ': nie podano zakresu.');
  var range = null;
  try {
    range = SpreadsheetApp.getActive().getRange(address);
  } catch (error) {
    // obsłużone niżej
  }
  if (!range) throw new Error(label + ': zakres "' + address + '" nie istnieje.');
  if (range.getNumColumns() !== 1) throw new Error(label + ': zakres musi mieć jedną kolumnę.');
  return range;
}

/** Zwraca wiersze {key, value, keyFormat, valueFormat}. */
function readSource_(keysAddress, valuesAddress) {
  var ranges = getSourceRanges_(keysAddress, valuesAddress);
  var keys = ranges.keys.getValues();
  var values = ranges.values.getValues();
  if (isBlankColumn_(keys)) throw new Error('Zakres indeksów jest pusty.');
  if (isBlankColumn_(values)) throw new Error('Zakres wartości jest pusty.');

  var keyFormats = ranges.keys.getNumberFormats();
  var valueFormats = ranges.values.getNumberFormats();
  var rows = [];
  for (var i = 0; i < keys.length; i++) {
    var key = keys[i][0];
    var value = values[i][0];
    if (String(key).trim() === '' || isError_(key) || isError_(value)) continue;
    rows.push({
      key: key,
      value: value,
      // tekst zapisujemy jako tekst, żeby nie zgubić np. zer wiodących
      keyFormat: typeof key === 'string' ? '@' : keyFormats[i][0],
      valueFormat: typeof value === 'string' ? '@' : valueFormats[i][0]
    });
  }
  if (!rows.length) throw new Error('Brak wierszy z indeksem i poprawną wartością.');
  return rows;
}

/** Czy kolumna zawiera wyłącznie puste teksty, zera i błędy. */
function isBlankColumn_(column) {
  return column.every(function (row) {
    var cell = row[0];
    if (cell === 0 || isError_(cell)) return true;
    var text = String(cell).trim();
    return text === '' || text === '0';
  });
}

function isError_(cell) {
  return typeof cell === 'string' &&
    /^(#(N\/A|REF!|DIV\/0!|VALUE!|NAME\?|NUM!|NULL!|ERROR!)|Loading\.\.\.)$/.test(cell);
}

function writeRows_(period, rows, upsert) {
  var sheet = getSheetWithHeaders_(TARGET_SHEET_NAME, TARGET_HEADERS);
  var periodDate = toPeriodDate_(period);
  var toAppend = rows;
  var updated = 0;

  if (upsert && sheet.getLastRow() > 1) {
    var existing = findPeriodRows_(sheet, period);
    var remaining = {};
    rows.forEach(function (row) {
      var key = String(row.key).trim();
      remaining[key] = (remaining[key] || 0) + 1;
    });

    toAppend = [];
    rows.forEach(function (row) {
      var key = String(row.key).trim();
      var matches = existing.get(key) || [];
      // n-te wystąpienie indeksu aktualizuje n-ty wpis; ostatnie bierze też
      // ewentualne nadmiarowe wpisy, żeby nie zostały nieaktualne wartości.
      var last = --remaining[key] === 0;
      var targets = matches.splice(0, last ? matches.length : 1);
      if (!targets.length) toAppend.push(row);
      targets.forEach(function (rowNumber) {
        sheet.getRange(rowNumber, 3).setNumberFormat(row.valueFormat).setValue(row.value);
        updated++;
      });
    });
  }

  if (toAppend.length) {
    var start = sheet.getLastRow() + 1;
    var missing = start + toAppend.length - 1 - sheet.getMaxRows();
    if (missing > 0) sheet.insertRowsAfter(sheet.getMaxRows(), missing);

    sheet.getRange(start, 1, toAppend.length, 3)
      .setNumberFormats(toAppend.map(function (row) {
        return ['yyyy-mm-dd', row.keyFormat, row.valueFormat];
      }))
      .setValues(toAppend.map(function (row) {
        return [periodDate, row.key, row.value];
      }));
  }
  return { added: toAppend.length, updated: updated };
}

/** Mapa: indeks -> numery wierszy z danego okresu. */
function findPeriodRows_(sheet, period) {
  var tz = getTimeZone_();
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  var map = new Map();
  data.forEach(function (row, i) {
    var cell = row[0];
    var cellPeriod = cell instanceof Date
      ? Utilities.formatDate(cell, tz, 'yyyy-MM')
      : String(cell).slice(0, 7);
    if (cellPeriod !== period) return;
    var key = String(row[1]).trim();
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(i + 2);
  });
  return map;
}

/** Zwraca arkusz z nagłówkami, tworząc jedno i drugie w razie potrzeby. */
function getSheetWithHeaders_(name, headers) {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  var current = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  var matches = headers.every(function (header, i) {
    return String(current[i]).trim() === header;
  });
  if (!matches) {
    // w pierwszym wierszu są dane: przesuwamy je w dół zamiast nadpisywać
    if (current.join('') !== '') sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

/**
 * Dodaje wiersz do dziennika tuż pod nagłówkami (najnowsze na górze). Błąd dziennika nie może przerwać harmonogramu
 * ani zmienić wyniku odczytu, więc trafia tylko do logów skryptu.
 */
function appendLog_(date, attempt, period, info) {
  try {
    var sheet = getSheetWithHeaders_(LOG_SHEET_NAME, LOG_HEADERS);
    sheet.insertRowAfter(1);
    sheet.getRange(2, 1, 1, 4)
      .clearFormat() // nowy wiersz może przejąć wygląd nagłówka
      .setNumberFormats([['yyyy-mm-dd hh:mm:ss', '@', 'yyyy-mm-dd', '@']])
      .setValues([[date, String(attempt), toPeriodDate_(period), info]]);
  } catch (error) {
    console.error('Nie udało się zapisać dziennika: ' + error.message);
  }
}

function toPeriodDate_(period) {
  return Utilities.parseDate(period + '-01', getTimeZone_(), 'yyyy-MM-dd');
}

/** Zastępuje wyzwalacz jednorazowym na podany czas i zapisuje stan. */
function scheduleAttempt_(state, wallTime) {
  deleteTriggers_();
  var trigger = ScriptApp.newTrigger(TRIGGER_HANDLER)
    .timeBased()
    .at(toInstant_(wallTime))
    .create();
  state.plannedAt = wallTime;
  state.triggerUid = trigger.getUniqueId();
  saveState_(state);
}

/** Usuwa wyzwalacze odczytu (wszystkie albo tylko o podanym id). */
function deleteTriggers_(uid) {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() !== TRIGGER_HANDLER) return;
    if (uid && trigger.getUniqueId() !== uid) return;
    ScriptApp.deleteTrigger(trigger);
  });
}

function parseWallTime_(text) {
  var m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})$/.exec(text || '');
  return m && { year: +m[1], month: +m[2], day: +m[3], time: m[4] + ':' + m[5] };
}

/** Miesiąc i dzień mogą wykraczać poza zakres; Date je normalizuje. */
function formatWallTime_(year, month, day, time) {
  return new Date(Date.UTC(year, month - 1, day)).toISOString().slice(0, 10) + 'T' + time;
}

/** Ta sama godzina następnego dnia. */
function retryAttempt_(planned) {
  var p = parseWallTime_(planned);
  return formatWallTime_(p.year, p.month, p.day + 1, p.time);
}

/**
 * Następny miesiąc, w dniu pierwotnie wybranym przez użytkownika (w krótszym
 * miesiącu: ostatni dzień).
 */
function nextMonthAttempt_(planned, day) {
  var p = parseWallTime_(planned);
  var daysInMonth = new Date(Date.UTC(p.year, p.month + 1, 0)).getUTCDate();
  return formatWallTime_(p.year, p.month + 1, Math.min(day, daysInMonth), p.time);
}

function toInstant_(wallTime) {
  return Utilities.parseDate(wallTime, getTimeZone_(), "yyyy-MM-dd'T'HH:mm");
}

function getTimeZone_() {
  return SpreadsheetApp.getActive().getSpreadsheetTimeZone();
}

function describeNow_() {
  return Utilities.formatDate(new Date(), getTimeZone_(), 'yyyy-MM-dd HH:mm');
}

function loadState_() {
  return JSON.parse(PropertiesService.getDocumentProperties().getProperty(STATE_KEY) || '{}');
}

function saveState_(state) {
  PropertiesService.getDocumentProperties().setProperty(STATE_KEY, JSON.stringify(state));
}

function withLock_(action) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(5 * 60 * 1000);
  try {
    return action();
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}
