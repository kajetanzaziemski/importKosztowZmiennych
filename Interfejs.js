/**
 * Menu i funkcje wywoływane z panelu bocznego.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Interfejs')
    .addItem('Ustawienia odczytywania danych', 'showSettingsPanel')
    .addToUi();
}

function showSettingsPanel() {
  var panel = HtmlService.createHtmlOutputFromFile('Panel')
    .setTitle('Ustawienia odczytywania danych');
  SpreadsheetApp.getUi().showSidebar(panel);
}

/** Stan wyświetlany w panelu. */
function getPanelState() {
  var state = loadState_();
  var tz = getTimeZone_();
  return {
    enabled: !!state.enabled,
    keysRange: state.keysRange || '',
    valuesRange: state.valuesRange || '',
    firstAttempt: state.firstAttempt || '',
    plannedAt: state.enabled ? state.plannedAt : '',
    lastResult: state.lastResult || '',
    currentPeriod: Utilities.formatDate(new Date(), tz, 'yyyy-MM'),
    timeZone: tz
  };
}

/** Przełącznik ON: zapisuje ustawienia i zakłada wyzwalacz czasowy. */
function enableSchedule(form) {
  return withLock_(function () {
    var state = loadState_();
    saveRanges_(state, form);

    var firstAttempt = String(form.firstAttempt || '');
    checkFirstAttempt_(firstAttempt);

    state.enabled = true;
    state.firstAttempt = firstAttempt;
    scheduleAttempt_(state, firstAttempt);
    return getPanelState();
  });
}

/**
 * Zmiana pól przy włączonym harmonogramie. Nowe zakresy zostaną użyte przy
 * następnej próbie; nowa data zastępuje zaplanowaną próbę.
 */
function applySettings(form) {
  return withLock_(function () {
    var state = loadState_();
    if (!state.enabled) return getPanelState();
    saveRanges_(state, form);

    var firstAttempt = String(form.firstAttempt || '');
    // bez zmiany daty nie ruszamy zaplanowanej próby (np. ponowienia)
    if (firstAttempt !== state.firstAttempt) {
      checkFirstAttempt_(firstAttempt);
      state.firstAttempt = firstAttempt;
      scheduleAttempt_(state, firstAttempt);
    } else {
      saveState_(state);
    }
    return getPanelState();
  });
}

function checkFirstAttempt_(firstAttempt) {
  if (!parseWallTime_(firstAttempt)) throw new Error('Wybierz datę i godzinę pierwszej próby.');
  if (toInstant_(firstAttempt).getTime() <= Date.now()) {
    throw new Error('Data pierwszej próby musi być w przyszłości.');
  }
}

/** Przełącznik OFF: usuwa wyzwalacz. */
function disableSchedule() {
  return withLock_(function () {
    var state = loadState_();
    deleteTriggers_();
    state.enabled = false;
    delete state.plannedAt;
    delete state.triggerUid;
    saveState_(state);
    return getPanelState();
  });
}

/** Przycisk "Aktualizuj dane za bieżący okres". */
function updateCurrentPeriod(form) {
  return withLock_(function () {
    var state = loadState_();
    var startedAt = new Date();
    var period = Utilities.formatDate(startedAt, getTimeZone_(), 'yyyy-MM');
    try {
      saveRanges_(state, form);
      saveState_(state);
      var result = importPeriod_(state, period, true);
    } catch (error) {
      appendLog_(startedAt, 'Wymuszona', period, error.message);
      state.lastResult = describeNow_() + ': okres ' + period + ', błąd: ' + error.message;
      saveState_(state);
      throw error;
    }

    appendLog_(startedAt, 'Wymuszona', period, 'OK');
    state.lastResult = describeNow_() + ': okres ' + period + ', zaktualizowano ' +
      result.updated + ', dodano ' + result.added + '.';
    saveState_(state);
    return getPanelState();
  });
}

/** Sprawdza zakresy z formularza i przepisuje je do stanu. */
function saveRanges_(state, form) {
  var keysRange = qualifyRange_(form.keysRange);
  var valuesRange = qualifyRange_(form.valuesRange);
  getSourceRanges_(keysRange, valuesRange);
  state.keysRange = keysRange;
  state.valuesRange = valuesRange;
}

/**
 * Dopisuje nazwę aktywnego arkusza do adresu bez nazwy arkusza, bo wyzwalacz
 * czasowy nie ma "aktywnego arkusza". Zakresy nazwane zostają bez zmian.
 */
function qualifyRange_(text) {
  var address = String(text || '').trim();
  if (!address || address.indexOf('!') !== -1) return address;
  var ss = SpreadsheetApp.getActive();
  if (ss.getRangeByName(address)) return address;
  return "'" + ss.getActiveSheet().getName().replace(/'/g, "''") + "'!" + address;
}
