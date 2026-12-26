/**
 * ============================================================================
 * Gmail Autosort (Google Sheets -> Gmail)
 * ============================================================================
 * Sortiert E-Mails im Gmail-Posteingang automatisch anhand einer Regeltabelle
 * in Google Sheets: entweder in existierende Gmail-Labels verschieben
 * (Label setzen + archivieren) oder in den Papierkorb verschieben.
 *
 * Einrichtung:
 * 1. Im Google Sheet: Erweiterungen -> Apps Script öffnen
 * 2. Diesen kompletten Code einfügen und speichern
 * 3. Google Sheet neu laden -> oben erscheint das Menü „Gmail Autosort“
 * 4. Im Menü „1. Sheet einrichten (Setup)“ klicken
 * 5. Alle weiteren Schritte stehen direkt im Tab „Anleitung & Legende“!
 * ============================================================================
 */

// ----------------------------------------------------------------------------
// 1. KONSTANTEN & STANDARDWERTE
// ----------------------------------------------------------------------------

var MENU_TITLE = 'Gmail Autosort';

var SHEET_NAMES = {
  RULES: 'Regeln',
  LEGEND: 'Anleitung & Legende',
  SETTINGS: 'Einstellungen',
  LOG: 'Log'
};

var ACTIONS = {
  MOVE: 'Verschieben',
  DELETE: 'Löschen'
};

var RULE_HEADERS = [
  'Aktiv',
  'Absender',
  'Betreff',
  'Empfänger',
  'Text',
  'Min. Alter (h)',
  'Aktion',
  'Ziel-Label',
  'Treffer',
  'Zuletzt genutzt',
  'Notiz'
];

// 0-basierte Spaltenindizes im Tab "Regeln"
var RULE_COL = {
  ACTIVE: 0,
  FROM: 1,
  SUBJECT: 2,
  TO: 3,
  BODY: 4,
  MIN_AGE_HOURS: 5,
  ACTION: 6,
  TARGET_LABEL: 7,
  HITS: 8,
  LAST_USED: 9,
  NOTE: 10
};

var LOG_HEADERS = [
  'Zeitstempel',
  'Modus',
  'Status',
  'Regel-Zeile',
  'Ziel-Label',
  'Absender',
  'Betreff',
  'Alter (h)',
  'Mail-Link',
  'Hinweis'
];

var SETTING_KEYS = {
  DEFAULT_MIN_AGE_HOURS: 'Standard-Mindestalter (Stunden)',
  DAILY_HOUR: 'Tägliche Uhrzeit (Stunde 0-23)',
  SKIP_STARRED: 'Mails mit Stern überspringen',
  MAX_THREADS_PER_RUN: 'Max. Threads pro Durchlauf',
  MAX_LOG_ROWS: 'Max. Log-Zeilen',
  SEND_ERROR_EMAIL: 'Warn-E-Mail bei Fehlern senden',
  USE_TURBO_SEARCH: 'Turbo-Suche (Gmail-Index nutzen)'
};

var DEFAULT_SETTINGS = {
  defaultMinAgeHours: 72,
  dailyHour: 3,
  skipStarred: true,
  maxThreadsPerRun: 200,
  maxLogRows: 1000,
  sendErrorEmail: true,
  useTurboSearch: true
};

var DAILY_TRIGGER_HANDLER = 'runDailyAutosort';
var MAX_RUNTIME_MS = 270000; // 4,5 Minuten (Sicherheitsabstand zum 6-Min.-GAS-Limit)
var SEARCH_PAGE_SIZE = 100;
var MAX_GMAIL_QUERY_CLAUSE_LEN = 350;
var RULE_VALIDATION_ROWS = 500;
var VALID_REGEX_FLAGS = /^[imsu]*$/;

// ----------------------------------------------------------------------------
// 2. MENÜ & ÖFFENTLICHE EINSTIEGSPUNKTE (GOOGLE APPS SCRIPT)
// ----------------------------------------------------------------------------

/**
 * Erstellt beim Öffnen des Google Sheets das eigene Menü „Gmail Autosort“.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_TITLE)
    .addItem('1. Sheet einrichten (Setup)', 'setupSheet')
    .addItem('2. Gmail-Labels aktualisieren', 'syncGmailLabels')
    .addSeparator()
    .addItem('3. Testlauf starten (Dry-Run)', 'runDryRun')
    .addItem('4. Jetzt sortieren (Live)', 'runLiveManual')
    .addSeparator()
    .addItem('5. Täglichen Trigger einrichten', 'installDailyTrigger')
    .addItem('6. Täglichen Trigger entfernen', 'removeDailyTrigger')
    .addToUi();
}

/**
 * Legt alle benötigten Tabs („Regeln“, „Anleitung & Legende“, „Einstellungen“, „Log“)
 * sauber an, ohne bereits vorhandene Regeln oder Logs zu überschreiben.
 */
function setupSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var rulesSheet = setupRulesSheet_(ss);
  setupLegendSheet_(ss);
  setupSettingsSheet_(ss);
  setupLogSheet_(ss);

  var labels = [];
  var labelSyncNote = '';
  try {
    labels = getSortedGmailLabelNames_();
    applyRulesSheetValidations_(rulesSheet, labels);
    labelSyncNote = '\n• ' + labels.length + ' Gmail-Labels als Dropdown geladen.';
  } catch (err) {
    applyRulesSheetValidations_(rulesSheet, []);
    labelSyncNote = '\n• Gmail-Labels konnten noch nicht geladen werden – bitte anschließend „2. Gmail-Labels aktualisieren“ ausführen.';
  }

  // Standard-Tab „Tabellenblatt1“ / „Sheet1“ entfernen, falls komplett leer
  removeUnusedDefaultSheet_(ss);

  // Tab „Regeln“ nach vorne holen und aktivieren
  ss.setActiveSheet(rulesSheet);

  SpreadsheetApp.getUi().alert(
    'Setup abgeschlossen',
    'Alle Tabs wurden eingerichtet:\n' +
      '• Regeln (deine Sortierregeln)\n' +
      '• Anleitung & Legende (Spickzettel für alle Befehle)\n' +
      '• Einstellungen (72h-Frist, Uhrzeit, Limits)\n' +
      '• Log (Protokoll aller Läufe)' +
      labelSyncNote +
      '\n\nTipp: Schau zuerst kurz in den Tab „Anleitung & Legende“ und starte vor dem Live-Betrieb einmal „3. Testlauf starten (Dry-Run)“.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Lädt alle in Gmail existierenden Labels und aktualisiert das Dropdown in „Regeln“.
 */
function syncGmailLabels() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rulesSheet = ss.getSheetByName(SHEET_NAMES.RULES);
  if (!rulesSheet) {
    SpreadsheetApp.getUi().alert(
      'Tab „Regeln“ fehlt',
      'Bitte führe zuerst „1. Sheet einrichten (Setup)“ im Menü aus.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  var labels = getSortedGmailLabelNames_();
  applyRulesSheetValidations_(rulesSheet, labels);

  SpreadsheetApp.getUi().alert(
    'Gmail-Labels aktualisiert',
    labels.length +
      ' existierende Gmail-Labels wurden als Dropdown in der Spalte „Ziel-Label“ hinterlegt.\n\n' +
      'Hinweis: Wenn du in Gmail neue Ordner/Labels anlegst, klicke diesen Menüpunkt einfach erneut.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Führt einen sicheren Testlauf (Dry-Run) aus, ohne E-Mails zu verändern.
 */
function runDryRun() {
  var summary = executeAutosort_(true, true);
  if (!summary) {
    return;
  }
  showRunSummaryDialog_(summary, true);
}

/**
 * Führt die Sortierung sofort manuell im Live-Modus aus.
 */
function runLiveManual() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    'Live-Sortierung starten?',
    'Die aktiven Regeln werden jetzt auf deinen Posteingang angewendet (Verschieben / Papierkorb).\n\n' +
      'Tipp: Falls du neue Regeln noch nicht getestet hast, brich ab und nutze zuerst „3. Testlauf starten (Dry-Run)“.',
    ui.ButtonSet.OK_CANCEL
  );
  if (response !== ui.Button.OK) {
    return;
  }

  var summary = executeAutosort_(false, true);
  if (!summary) {
    return;
  }
  showRunSummaryDialog_(summary, false);
}

/**
 * Handler für den automatischen täglichen Zeittrigger.
 */
function runDailyAutosort() {
  executeAutosort_(false, false);
}

/**
 * Richtet den täglichen automatischen Zeittrigger gemäß Tab „Einstellungen“ ein.
 */
function installDailyTrigger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = readSettings_(ss);
  var hour = settings.dailyHour;

  if (typeof hour !== 'number' || !isFinite(hour) || hour < 0 || hour > 23 || Math.floor(hour) !== hour) {
    SpreadsheetApp.getUi().alert(
      'Ungültige Uhrzeit',
      'Im Tab „Einstellungen“ muss für „' +
        SETTING_KEYS.DAILY_HOUR +
        '“ eine ganze Zahl zwischen 0 und 23 stehen (z. B. 3 für 03:00–04:00 Uhr).',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  deleteDailyTriggers_();

  ScriptApp.newTrigger(DAILY_TRIGGER_HANDLER)
    .timeBased()
    .everyDays(1)
    .atHour(hour)
    .create();

  var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  var paddedStart = padTwo_(hour) + ':00';
  var paddedEnd = padTwo_((hour + 1) % 24) + ':00';

  SpreadsheetApp.getUi().alert(
    'Täglicher Trigger eingerichtet',
    'Gmail Autosort läuft ab sofort automatisch einmal täglich zwischen ' +
      paddedStart +
      ' und ' +
      paddedEnd +
      ' Uhr (Zeitzone: ' +
      tz +
      ').\n\n' +
      'Wenn du die Uhrzeit später in „Einstellungen“ änderst, klicke diesen Menüpunkt einfach erneut.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Entfernt alle täglichen Zeittrigger von Gmail Autosort.
 */
function removeDailyTrigger() {
  var removed = deleteDailyTriggers_();
  SpreadsheetApp.getUi().alert(
    'Trigger entfernt',
    removed > 0
      ? removed + ' automatische(r) Trigger wurde(n) entfernt. Deine Regeln bleiben erhalten.'
      : 'Es war kein aktiver automatischer Trigger vorhanden.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

// ----------------------------------------------------------------------------
// 3. REINE KERNLOGIK (UNIT-TESTBAR OHNE GOOGLE-API-ABHÄNGIGKEITEN)
// ----------------------------------------------------------------------------

/**
 * Parst die Key-Value-Zeilen aus dem Tab „Einstellungen“ mit sicheren Fallbacks.
 *
 * @param {Array<Array<*>>} rows Alle Zeilen inkl. Kopfzeile
 * @return {Object} Normalisiertes Settings-Objekt
 */
function parseSettingsMap(rows) {
  var settings = {
    defaultMinAgeHours: DEFAULT_SETTINGS.defaultMinAgeHours,
    dailyHour: DEFAULT_SETTINGS.dailyHour,
    skipStarred: DEFAULT_SETTINGS.skipStarred,
    maxThreadsPerRun: DEFAULT_SETTINGS.maxThreadsPerRun,
    maxLogRows: DEFAULT_SETTINGS.maxLogRows,
    sendErrorEmail: DEFAULT_SETTINGS.sendErrorEmail,
    useTurboSearch: DEFAULT_SETTINGS.useTurboSearch
  };

  if (!Array.isArray(rows) || rows.length <= 1) {
    return settings;
  }

  for (var i = 1; i < rows.length; i++) {
    var key = String(rows[i][0] == null ? '' : rows[i][0]).trim();
    var rawVal = rows[i][1];

    if (key === SETTING_KEYS.DEFAULT_MIN_AGE_HOURS) {
      var minAge = parseNonNegativeNumber(rawVal);
      if (minAge !== null) {
        settings.defaultMinAgeHours = minAge;
      }
    } else if (key === SETTING_KEYS.DAILY_HOUR) {
      var hour = parseNonNegativeNumber(rawVal);
      if (hour !== null && hour <= 23 && Math.floor(hour) === hour) {
        settings.dailyHour = hour;
      }
    } else if (key === SETTING_KEYS.SKIP_STARRED) {
      var skipStarred = parseBooleanValue(rawVal);
      if (skipStarred !== null) {
        settings.skipStarred = skipStarred;
      }
    } else if (key === SETTING_KEYS.MAX_THREADS_PER_RUN) {
      var maxThreads = parseNonNegativeNumber(rawVal);
      if (maxThreads !== null && maxThreads >= 1) {
        settings.maxThreadsPerRun = Math.floor(maxThreads);
      }
    } else if (key === SETTING_KEYS.MAX_LOG_ROWS) {
      var maxLog = parseNonNegativeNumber(rawVal);
      if (maxLog !== null && maxLog >= 10) {
        settings.maxLogRows = Math.floor(maxLog);
      }
    } else if (key === SETTING_KEYS.SEND_ERROR_EMAIL) {
      var sendErr = parseBooleanValue(rawVal);
      if (sendErr !== null) {
        settings.sendErrorEmail = sendErr;
      }
    } else if (key === SETTING_KEYS.USE_TURBO_SEARCH) {
      var useTurbo = parseBooleanValue(rawVal);
      if (useTurbo !== null) {
        settings.useTurboSearch = useTurbo;
      }
    }
  }

  return settings;
}

/**
 * Parst eine Zahl >= 0 (akzeptiert auch deutsches Dezimalkomma wie „12,5“).
 *
 * @param {*} raw
 * @return {number|null}
 */
function parseNonNegativeNumber(raw) {
  if (raw === '' || raw === null || raw === undefined || typeof raw === 'boolean') {
    return null;
  }
  if (typeof raw === 'number') {
    return isFinite(raw) && raw >= 0 ? raw : null;
  }
  var normalized = String(raw).trim().replace(',', '.');
  if (normalized === '') {
    return null;
  }
  var parsed = Number(normalized);
  return isFinite(parsed) && parsed >= 0 ? parsed : null;
}

/**
 * Parst Wahrheitswerte aus Google Sheets (Boolean oder Text wie JA/NEIN/TRUE/FALSE).
 *
 * @param {*} raw
 * @return {boolean|null}
 */
function parseBooleanValue(raw) {
  if (typeof raw === 'boolean') {
    return raw;
  }
  if (raw === null || raw === undefined) {
    return null;
  }
  var s = String(raw).trim().toLowerCase();
  if (s === 'true' || s === 'ja' || s === 'yes' || s === '1' || s === 'wahr') {
    return true;
  }
  if (s === 'false' || s === 'nein' || s === 'no' || s === '0' || s === 'falsch') {
    return false;
  }
  return null;
}

/**
 * Teilt einen Suchausdruck an Top-Level-„|“-Zeichen, ohne „|“ innerhalb von
 * Regex-Literalen (/a|b/) zu zerschneiden.
 *
 * @param {string} expression
 * @return {Array<string>}
 */
function splitTopLevelPipes(expression) {
  var tokens = [];
  var current = '';
  var inRegex = false;
  var inCharClass = false;
  var escaped = false;

  for (var i = 0; i < expression.length; i++) {
    var ch = expression.charAt(i);

    if (inRegex) {
      current += ch;
      if (escaped) {
        escaped = false;
      } else if (ch === '\\') {
        escaped = true;
      } else if (ch === '[' && !inCharClass) {
        inCharClass = true;
      } else if (ch === ']' && inCharClass) {
        inCharClass = false;
      } else if (ch === '/' && !inCharClass) {
        inRegex = false;
      }
      continue;
    }

    if (ch === '|') {
      tokens.push(current);
      current = '';
      continue;
    }

    // Beginnt ein Regex-Literal? Nur wenn vor „/“ im aktuellen Token nur Leerzeichen
    // oder ein einzelnes führendes „!“ stehen UND später noch ein schließendes „/“ kommt.
    if (ch === '/') {
      var prefix = current.trim();
      if ((prefix === '' || prefix === '!') && hasClosingRegexSlash_(expression, i + 1)) {
        inRegex = true;
        inCharClass = false;
        escaped = false;
      }
    }

    current += ch;
  }

  tokens.push(current);
  return tokens;
}

/**
 * Prüft, ob ab startIndex ein schließendes „/“ für ein Regex-Literal existiert
 * (entweder am Token-Ende oder gefolgt von gültigen Flags vor „|“/Ende).
 *
 * @param {string} str
 * @param {number} startIndex
 * @return {boolean}
 */
function hasClosingRegexSlash_(str, startIndex) {
  var inCharClass = false;
  var escaped = false;

  for (var i = startIndex; i < str.length; i++) {
    var ch = str.charAt(i);
    if (escaped) {
      escaped = false;
      continue;
    }
    if (ch === '\\') {
      escaped = true;
      continue;
    }
    if (ch === '[' && !inCharClass) {
      inCharClass = true;
      continue;
    }
    if (ch === ']' && inCharClass) {
      inCharClass = false;
      continue;
    }
    if (ch === '/' && !inCharClass) {
      // Prüfen, ob bis zum nächsten „|“ oder Stringende nur gültige Regex-Flags + Whitespace folgen
      var j = i + 1;
      var flags = '';
      while (j < str.length && str.charAt(j) !== '|') {
        flags += str.charAt(j);
        j++;
      }
      var trimmedFlags = flags.trim();
      if (VALID_REGEX_FLAGS.test(trimmedFlags) && !hasDuplicateChars_(trimmedFlags)) {
        return true;
      }
    }
  }
  return false;
}

/**
 * Prüft auf doppelte Zeichen (z. B. ungültiges Flag „ii“).
 *
 * @param {string} str
 * @return {boolean}
 */
function hasDuplicateChars_(str) {
  var seen = {};
  for (var i = 0; i < str.length; i++) {
    var ch = str.charAt(i);
    if (seen[ch]) {
      return true;
    }
    seen[ch] = true;
  }
  return false;
}

/**
 * Parst eine einzelne Filterzelle in positive (ODER) und negative (!-Ausschluss) Matcher.
 *
 * Unterstützte Syntax:
 * - Normaler Text: Groß-/Kleinschreibung egal („enthält“)
 * - `|` trennt Alternativen: `amazon | amzn`
 * - `!` am Token-Anfang schließt aus: `!werbung`
 * - `/muster/` oder `/muster/i`: Regulärer Ausdruck (immer case-insensitive, auch `!/muster/`)
 *
 * @param {*} rawExpression
 * @param {string} fieldName Name der Spalte für verständliche Fehlermeldungen
 * @return {{empty: boolean, positive: Array<Object>, negative: Array<Object>, error: string|null}}
 */
function parseFieldExpression(rawExpression, fieldName) {
  var text = String(rawExpression == null ? '' : rawExpression).trim();
  if (text === '') {
    return { empty: true, positive: [], negative: [], error: null };
  }

  var rawTokens = splitTopLevelPipes(text);
  var positive = [];
  var negative = [];

  for (var i = 0; i < rawTokens.length; i++) {
    var token = rawTokens[i].trim();
    if (token === '') {
      continue;
    }

    var isNegated = false;
    if (token.charAt(0) === '!') {
      isNegated = true;
      token = token.slice(1).trim();
      if (token === '') {
        return {
          empty: false,
          positive: [],
          negative: [],
          error: 'Leeres Ausschluss-Kriterium „!“ in Spalte „' + fieldName + '“.'
        };
      }
    }

    var compiled = compileTokenMatcher_(token, fieldName);
    if (compiled.error) {
      return {
        empty: false,
        positive: [],
        negative: [],
        error: compiled.error
      };
    }

    if (isNegated) {
      negative.push(compiled.matcher);
    } else {
      positive.push(compiled.matcher);
    }
  }

  if (positive.length === 0 && negative.length === 0) {
    return { empty: true, positive: [], negative: [], error: null };
  }

  return {
    empty: false,
    positive: positive,
    negative: negative,
    error: null
  };
}

/**
 * Kompiliert ein einzelnes Token entweder als Regex (/.../) oder als Substring-Matcher.
 *
 * @param {string} token
 * @param {string} fieldName
 * @return {{matcher: Object|null, error: string|null}}
 */
function compileTokenMatcher_(token, fieldName) {
  if (token.charAt(0) === '/' && token.length >= 2) {
    var lastSlash = token.lastIndexOf('/');
    if (lastSlash > 0) {
      var flagPart = token.slice(lastSlash + 1);
      if (VALID_REGEX_FLAGS.test(flagPart) && !hasDuplicateChars_(flagPart)) {
        var pattern = token.slice(1, lastSlash);
        if (pattern === '') {
          return {
            matcher: null,
            error: 'Leerer regulärer Ausdruck „//“ in Spalte „' + fieldName + '“.'
          };
        }
        var finalFlags = flagPart.indexOf('i') === -1 ? flagPart + 'i' : flagPart;
        try {
          var regex = new RegExp(pattern, finalFlags);
          return {
            matcher: { type: 'regex', regex: regex, raw: token },
            error: null
          };
        } catch (err) {
          return {
            matcher: null,
            error:
              'Ungültiger regulärer Ausdruck in Spalte „' +
              fieldName +
              '“ (' +
              token +
              '): ' +
              err.message
          };
        }
      }
    }
  }

  return {
    matcher: {
      type: 'substring',
      needle: token.toLowerCase(),
      raw: token
    },
    error: null
  };
}

/**
 * Wertet einen geparsten Feld-Matcher gegen einen konkreten Textwert aus.
 *
 * @param {{empty: boolean, positive: Array<Object>, negative: Array<Object>}} fieldMatcher
 * @param {string} fieldValue
 * @return {boolean}
 */
function evaluateFieldMatcher(fieldMatcher, fieldValue) {
  if (!fieldMatcher || fieldMatcher.empty) {
    return true;
  }

  var text = String(fieldValue == null ? '' : fieldValue);
  var lowerText = text.toLowerCase();

  // 1. Ausschlüsse prüfen: Sobald ein „!“-Begriff passt -> sofort false
  for (var i = 0; i < fieldMatcher.negative.length; i++) {
    if (testSingleMatcher_(fieldMatcher.negative[i], text, lowerText)) {
      return false;
    }
  }

  // 2. Positive Begriffe prüfen (ODER): Mindestens einer muss passen
  if (fieldMatcher.positive.length === 0) {
    return true;
  }

  for (var j = 0; j < fieldMatcher.positive.length; j++) {
    if (testSingleMatcher_(fieldMatcher.positive[j], text, lowerText)) {
      return true;
    }
  }

  return false;
}

/**
 * @param {Object} matcher
 * @param {string} text
 * @param {string} lowerText
 * @return {boolean}
 */
function testSingleMatcher_(matcher, text, lowerText) {
  if (matcher.type === 'regex') {
    return matcher.regex.test(text);
  }
  return lowerText.indexOf(matcher.needle) !== -1;
}

/**
 * Parst und validiert alle Zeilen aus dem Tab „Regeln“.
 *
 * Wichtig für Top-Down-Priorität:
 * Hat eine Regel gültige Suchkriterien, aber ein unbekanntes Ziel-Label in Gmail,
 * bleibt sie als blockierte Regel (`targetLabelMissing: true`) in der Reihenfolge,
 * damit passende Mails NICHT fälschlich in eine allgemeinere Regel weiter unten fallen!
 *
 * @param {Array<Array<*>>} rows Alle Zeilen inkl. Kopfzeile
 * @param {Array<string>} existingLabelNames Alle in Gmail existierenden Label-Namen
 * @param {number} defaultMinAgeHours Standard-Mindestalter in Stunden
 * @return {{rules: Array<Object>, warnings: Array<{rowNumber: number, message: string}>}}
 */
function parseRules(rows, existingLabelNames, defaultMinAgeHours) {
  var rules = [];
  var warnings = [];

  // Case-insensitives Lookup für bestehende Gmail-Labels (Gmail-Labels sind selbst case-insensitiv)
  var labelLookup = {};
  for (var l = 0; l < existingLabelNames.length; l++) {
    var name = String(existingLabelNames[l]);
    labelLookup[name.toLowerCase()] = name;
  }

  if (!Array.isArray(rows) || rows.length <= 1) {
    return { rules: rules, warnings: warnings };
  }

  for (var i = 1; i < rows.length; i++) {
    var row = rows[i] || [];
    var rowNumber = i + 1; // 1-basierte Zeilennummer im Google Sheet

    var activeVal = parseBooleanValue(row[RULE_COL.ACTIVE]);
    if (activeVal !== true) {
      continue;
    }

    var fromParsed = parseFieldExpression(row[RULE_COL.FROM], 'Absender');
    var subjectParsed = parseFieldExpression(row[RULE_COL.SUBJECT], 'Betreff');
    var toParsed = parseFieldExpression(row[RULE_COL.TO], 'Empfänger');
    var bodyParsed = parseFieldExpression(row[RULE_COL.BODY], 'Text');

    var parseError =
      fromParsed.error || subjectParsed.error || toParsed.error || bodyParsed.error;
    if (parseError) {
      warnings.push({
        rowNumber: rowNumber,
        message: 'Zeile ' + rowNumber + ': ' + parseError + ' Regel wird übersprungen.'
      });
      continue;
    }

    if (fromParsed.empty && subjectParsed.empty && toParsed.empty && bodyParsed.empty) {
      warnings.push({
        rowNumber: rowNumber,
        message:
          'Zeile ' +
          rowNumber +
          ': Regel ist aktiv, hat aber kein Suchkriterium (Absender/Betreff/Empfänger/Text). Aus Sicherheitsgründen übersprungen.'
      });
      continue;
    }

    // Min. Alter (h) prüfen
    var rawMinAge = row[RULE_COL.MIN_AGE_HOURS];
    var minAgeHours = defaultMinAgeHours;
    if (rawMinAge !== '' && rawMinAge !== null && rawMinAge !== undefined) {
      var parsedAge = parseNonNegativeNumber(rawMinAge);
      if (parsedAge === null) {
        warnings.push({
          rowNumber: rowNumber,
          message:
            'Zeile ' +
            rowNumber +
            ': Ungültiger Wert „' +
            rawMinAge +
            '“ in „Min. Alter (h)“. Bitte Zahl >= 0 eingeben oder leer lassen. Regel wird übersprungen.'
        });
        continue;
      }
      minAgeHours = parsedAge;
    }

    // Aktion prüfen
    var rawAction = String(row[RULE_COL.ACTION] == null ? '' : row[RULE_COL.ACTION]).trim();
    var actionLower = rawAction.toLowerCase();
    var normalizedAction = null;
    if (actionLower === ACTIONS.MOVE.toLowerCase()) {
      normalizedAction = ACTIONS.MOVE;
    } else if (actionLower === ACTIONS.DELETE.toLowerCase() || actionLower === 'loeschen') {
      normalizedAction = ACTIONS.DELETE;
    } else {
      warnings.push({
        rowNumber: rowNumber,
        message:
          'Zeile ' +
          rowNumber +
          ': Ungültige Aktion „' +
          rawAction +
          '“. Erlaubt sind „' +
          ACTIONS.MOVE +
          '“ oder „' +
          ACTIONS.DELETE +
          '“. Regel wird übersprungen.'
      });
      continue;
    }

    // Ziel-Label prüfen (nur bei „Verschieben“ relevant)
    var rawLabel = String(row[RULE_COL.TARGET_LABEL] == null ? '' : row[RULE_COL.TARGET_LABEL]).trim();
    var resolvedLabel = '';
    var targetLabelMissing = false;
    var blockReason = '';

    if (normalizedAction === ACTIONS.MOVE) {
      if (rawLabel === '') {
        targetLabelMissing = true;
        blockReason =
          'Zeile ' +
          rowNumber +
          ': Aktion ist „Verschieben“, aber kein Ziel-Label angegeben. Passende Mails bleiben unangetastet.';
        warnings.push({ rowNumber: rowNumber, message: blockReason });
      } else {
        var matchedExistingLabel = labelLookup[rawLabel.toLowerCase()];
        if (!matchedExistingLabel) {
          targetLabelMissing = true;
          blockReason =
            'Zeile ' +
            rowNumber +
            ': Gmail-Label „' +
            rawLabel +
            '“ existiert nicht in Gmail (Tippfehler-Schutz). Passende Mails bleiben unangetastet.';
          warnings.push({ rowNumber: rowNumber, message: blockReason });
        } else {
          resolvedLabel = matchedExistingLabel;
        }
      }
    }

    var currentHits = parseNonNegativeNumber(row[RULE_COL.HITS]);

    rules.push({
      rowNumber: rowNumber,
      from: fromParsed,
      subject: subjectParsed,
      to: toParsed,
      body: bodyParsed,
      minAgeHours: minAgeHours,
      action: normalizedAction,
      targetLabel: resolvedLabel,
      requestedLabel: rawLabel,
      targetLabelMissing: targetLabelMissing,
      blockReason: blockReason,
      existingHits: currentHits !== null ? Math.floor(currentHits) : 0
    });
  }

  return { rules: rules, warnings: warnings };
}

/**
 * Extrahiert die reine E-Mail-Adresse (kleingeschrieben) aus einem Mail-Header wie
 * `"Max Mustermann" <Max@Example.de>`.
 *
 * @param {string} headerValue
 * @return {string}
 */
function extractEmailAddress(headerValue) {
  var text = String(headerValue == null ? '' : headerValue).trim();
  if (text === '') {
    return '';
  }
  var angleMatch = text.match(/<([^<>@\s]+@[^<>@\s]+)>/);
  if (angleMatch) {
    return angleMatch[1].trim().toLowerCase();
  }
  var plainMatch = text.match(/([^\s<>",;]+@[^\s<>",;]+)/);
  if (plainMatch) {
    return plainMatch[1].trim().toLowerCase();
  }
  return text.toLowerCase();
}

/**
 * Wählt in einem Gmail-Thread die neueste eingehende Nachricht aus.
 * Ignoriert Entwürfe, bereits im Papierkorb liegende Nachrichten sowie eigene
 * gesendete Antworten (inkl. Aliase).
 *
 * @param {Array<{from: string, isDraft: boolean, isInTrash: boolean}>} messages Chronologisch (alt -> neu)
 * @param {Array<string>} ownEmails Liste eigener E-Mail-Adressen (kleingeschrieben)
 * @return {Object|null}
 */
function selectLatestIncomingMessage(messages, ownEmails) {
  if (!Array.isArray(messages) || messages.length === 0) {
    return null;
  }

  var ownSet = {};
  for (var e = 0; e < ownEmails.length; e++) {
    var addr = String(ownEmails[e] == null ? '' : ownEmails[e]).trim().toLowerCase();
    if (addr) {
      ownSet[addr] = true;
    }
  }

  for (var i = messages.length - 1; i >= 0; i--) {
    var msg = messages[i];
    if (!msg || msg.isDraft || msg.isInTrash) {
      continue;
    }
    var senderEmail = extractEmailAddress(msg.from);
    if (senderEmail && ownSet[senderEmail]) {
      continue;
    }
    return msg;
  }

  return null;
}

/**
 * Baut eine möglichst schnelle, aber 100 % verlustfreie Gmail-Suchquery.
 * Bei Mindestaltern >= 48h wird ein sicherer `older_than`-Vorfilter mit 1 Tag Puffer
 * genutzt (wegen ganztägiger Rundung in der Gmail-Suche); die exakte Stundenprüfung
 * erfolgt anschließend in Millisekunden.
 *
 * @param {Array<Object>} rules Geparste aktive Regeln
 * @param {Object} settings
 * @return {string}
 */
function buildGmailSearchQuery(rules, settings) {
  var minEffectiveHours = settings.defaultMinAgeHours;
  if (Array.isArray(rules) && rules.length > 0) {
    minEffectiveHours = Infinity;
    for (var i = 0; i < rules.length; i++) {
      if (rules[i].minAgeHours < minEffectiveHours) {
        minEffectiveHours = rules[i].minAgeHours;
      }
    }
  }

  return buildBaseGmailQuery_(settings.skipStarred, minEffectiveHours);
}

/**
 * Erzeugt die Basis-Gmail-Query (`in:inbox`, optional `-is:starred` & `older_than`).
 *
 * @param {boolean} skipStarred
 * @param {number} minEffectiveHours
 * @return {string}
 */
function buildBaseGmailQuery_(skipStarred, minEffectiveHours) {
  var parts = ['in:inbox'];

  if (skipStarred) {
    parts.push('-is:starred');
  }

  if (isFinite(minEffectiveHours) && minEffectiveHours >= 48) {
    var safeDays = Math.floor(minEffectiveHours / 24) - 1;
    if (safeDays >= 1) {
      parts.push('older_than:' + safeDays + 'd');
    }
  }

  return parts.join(' ');
}

/**
 * Bereitet einen Suchbegriff für die Gmail-Suchleiste (Turbo-Vorfilter) auf.
 * Entfernt führende/nachgestellte Trennzeichen wie `@` oder `.` (Obermenge ->
 * exakte Prüfung erfolgt danach immer in JavaScript).
 *
 * @param {string} needle
 * @return {string|null}
 */
function toGmailSearchTerm_(needle) {
  var cleaned = String(needle == null ? '' : needle)
    .trim()
    .replace(/^[@.\-_"'()]+|[@.\-_"'()]+$/g, '')
    .trim();

  if (!/[a-z0-9äöüß]{2,}/i.test(cleaned)) {
    return null;
  }

  if (/[\s"():{}<>]/.test(cleaned)) {
    return '"' + cleaned.replace(/"/g, '\\"') + '"';
  }

  return cleaned;
}

/**
 * Erzeugt flache, atomare Gmail-Suchbegriffe für eine einzelne Filterspalte, falls alle
 * positiven Begriffe der Spalte einfache Klartext-Begriffe (keine Regexe) sind.
 *
 * Wichtig wegen Gmail-Suchindex-Eigenheiten:
 * - Bei `from`: Wörter OHNE Punkt/`@` (z. B. `ebay`, `amazon`) werden als freies Wort
 *   gesucht, da `from:ebay` in Gmail Subdomains wie `@reply.ebay.de` verfehlen kann.
 *   Die exakte Prüfung auf die Absender-Zeile erfolgt danach immer in JavaScript!
 * - Domains/Adressen MIT Punkt/`@` (z. B. `ebay.de`, `info@ebay.de`) nutzen `from:`.
 *
 * @param {Object} fieldMatcher
 * @param {'from'|'subject'|'to'|'body'} fieldType
 * @return {Array<string>|null}
 */
function buildFieldSearchTerms_(fieldMatcher, fieldType) {
  if (!fieldMatcher || fieldMatcher.empty || fieldMatcher.positive.length === 0) {
    return null;
  }

  var terms = [];
  for (var i = 0; i < fieldMatcher.positive.length; i++) {
    var m = fieldMatcher.positive[i];
    if (m.type !== 'substring') {
      return null;
    }
    var term = toGmailSearchTerm_(m.needle);
    if (!term) {
      return null;
    }

    if (fieldType === 'from') {
      var hasDomainOrAddress = term.indexOf('.') !== -1 || term.indexOf('@') !== -1;
      terms.push(hasDomainOrAddress ? 'from:' + term : term);
    } else if (fieldType === 'subject') {
      terms.push('subject:' + term);
    } else if (fieldType === 'to') {
      terms.push('to:' + term);
      terms.push('cc:' + term);
    } else {
      terms.push(term);
    }
  }

  return terms;
}

/**
 * Liefert flache, atomare Gmail-Suchbegriffe (OHNE verschachtelte Klammern!) für eine Regel.
 * Da mehrere Spalten UND-verknüpft sind, reicht die beste/engste durchsuchbare Spalte
 * (Priorität: Absender > Betreff > Empfänger > Text) als 100 % verlustfreier Vorfilter.
 * Gibt `null` zurück, wenn die Regel nur Regexe oder reine `!`-Ausschlüsse enthält.
 *
 * @param {Object} rule
 * @return {Array<string>|null}
 */
function buildRuleSearchTerms(rule) {
  var candidates = [
    { matcher: rule.from, type: 'from' },
    { matcher: rule.subject, type: 'subject' },
    { matcher: rule.to, type: 'to' },
    { matcher: rule.body, type: 'body' }
  ];

  for (var i = 0; i < candidates.length; i++) {
    var terms = buildFieldSearchTerms_(candidates[i].matcher, candidates[i].type);
    if (terms && terms.length > 0) {
      return terms;
    }
  }

  return null;
}

/**
 * Erstellt einen optimalen Suchplan für Gmail:
 * - Im Turbo-Modus werden alle indizierbaren Regeln als strikt FLACHE OR-Queries ohne
 *   verschachtelte Klammern gebaut (Gmail-Parser unterstützt keine verschachtelten Klammern!).
 * - Nur falls eine aktive Regel gar keinen positiven Klartext-Begriff enthält
 *   (z. B. reines Regex oder reines `!werbung`), wird zusätzlich ein Komplett-Scan geplant.
 *
 * @param {Array<Object>} runnableRules Ausführbare aktive Regeln
 * @param {Object} settings
 * @return {{turboQueries: Array<string>, needsFullScan: boolean, fullScanQuery: string}}
 */
function buildSearchPlans(runnableRules, settings) {
  if (!settings.useTurboSearch) {
    return {
      turboQueries: [],
      needsFullScan: true,
      fullScanQuery: buildGmailSearchQuery(runnableRules, settings)
    };
  }

  var termMap = {};
  var uniqueItems = [];
  var needsFullScan = false;

  for (var i = 0; i < runnableRules.length; i++) {
    var rule = runnableRules[i];
    var terms = buildRuleSearchTerms(rule);
    if (!terms || terms.length === 0) {
      needsFullScan = true;
      continue;
    }

    for (var t = 0; t < terms.length; t++) {
      var term = terms[t];
      if (termMap[term]) {
        if (rule.minAgeHours < termMap[term].minAgeHours) {
          termMap[term].minAgeHours = rule.minAgeHours;
        }
      } else {
        var item = { term: term, minAgeHours: rule.minAgeHours };
        termMap[term] = item;
        uniqueItems.push(item);
      }
    }
  }

  // Nach older_than-Bucket gruppieren, damit eine 24h-Regel nicht die 72h-Regeln bremst
  var buckets = {};
  var bucketOrder = [];
  for (var b = 0; b < uniqueItems.length; b++) {
    var it = uniqueItems[b];
    var bucketDays = it.minAgeHours >= 48 ? Math.max(0, Math.floor(it.minAgeHours / 24) - 1) : 0;
    var bucketKey = String(bucketDays);
    if (!buckets[bucketKey]) {
      buckets[bucketKey] = { safeDays: bucketDays, items: [] };
      bucketOrder.push(bucketKey);
    }
    buckets[bucketKey].items.push(it);
  }

  // Atomare Begriffe je Bucket in flache OR-Blöcke packen (strikt 1 Klammer-Ebene, kein Nesting!)
  var turboQueries = [];
  for (var k = 0; k < bucketOrder.length; k++) {
    var bucket = buckets[bucketOrder[k]];
    var currentChunk = [];
    var currentLen = 0;

    for (var j = 0; j < bucket.items.length; j++) {
      var entry = bucket.items[j];
      var addedLen = entry.term.length + (currentChunk.length > 0 ? 4 : 0);
      if (currentChunk.length > 0 && currentLen + addedLen > MAX_GMAIL_QUERY_CLAUSE_LEN) {
        turboQueries.push(buildChunkQuery_(currentChunk, settings.skipStarred, bucket.safeDays));
        currentChunk = [];
        currentLen = 0;
      }
      currentChunk.push(entry);
      currentLen += addedLen;
    }
    if (currentChunk.length > 0) {
      turboQueries.push(buildChunkQuery_(currentChunk, settings.skipStarred, bucket.safeDays));
    }
  }

  return {
    turboQueries: turboQueries,
    needsFullScan: needsFullScan,
    fullScanQuery: needsFullScan ? buildGmailSearchQuery(runnableRules, settings) : ''
  };
}

/**
 * @param {Array<{term: string}>} chunk
 * @param {boolean} skipStarred
 * @param {number} safeDays
 * @return {string}
 */
function buildChunkQuery_(chunk, skipStarred, safeDays) {
  var parts = ['in:inbox'];
  if (skipStarred) {
    parts.push('-is:starred');
  }
  if (safeDays >= 1) {
    parts.push('older_than:' + safeDays + 'd');
  }
  var terms = [];
  for (var i = 0; i < chunk.length; i++) {
    terms.push(chunk[i].term);
  }
  parts.push(terms.length === 1 ? terms[0] : '(' + terms.join(' OR ') + ')');
  return parts.join(' ');
}

/**
 * Bewertet einen Thread gegen die geordnete Regelliste (strikt Top-Down).
 *
 * @param {Object} threadData
 *   {
 *     id: string,
 *     lastMessageDateMs: number,
 *     messages: Array<{from: string, subject: string, to: string, cc: string, isDraft: boolean, isInTrash: boolean, getPlainBody: function(): string}>
 *   }
 * @param {Array<Object>} rules Geparste aktive Regeln in Prioritätsreihenfolge
 * @param {number} nowMs Aktueller Zeitstempel in Millisekunden
 * @param {Array<string>} ownEmails Eigene E-Mail-Adressen + Aliase
 * @return {Object}
 *   {
 *     decision: 'NO_INCOMING' | 'NO_MATCH' | 'TOO_YOUNG' | 'BLOCKED_MISSING_LABEL' | 'APPLY',
 *     rule: Object|null,
 *     message: Object|null,
 *     ageHours: number
 *   }
 */
function evaluateThreadAgainstRules(threadData, rules, nowMs, ownEmails) {
  var ageHours = Math.max(0, (nowMs - threadData.lastMessageDateMs) / 3600000);
  var incoming = selectLatestIncomingMessage(threadData.messages, ownEmails);

  if (!incoming) {
    return {
      decision: 'NO_INCOMING',
      rule: null,
      message: null,
      ageHours: ageHours
    };
  }

  var recipients = [incoming.to || '', incoming.cc || ''].filter(Boolean).join(', ');
  var cachedBody = null;
  var bodyLoaded = false;

  for (var i = 0; i < rules.length; i++) {
    var rule = rules[i];

    // Günstige Header-Filter zuerst prüfen
    if (!evaluateFieldMatcher(rule.from, incoming.from)) {
      continue;
    }
    if (!evaluateFieldMatcher(rule.subject, incoming.subject)) {
      continue;
    }
    if (!evaluateFieldMatcher(rule.to, recipients)) {
      continue;
    }

    // Nachrichtentext nur laden, wenn die Regel tatsächlich einen Text-Filter besitzt
    if (!rule.body.empty) {
      if (!bodyLoaded) {
        cachedBody =
          typeof incoming.getPlainBody === 'function'
            ? String(incoming.getPlainBody() || '')
            : String(incoming.plainBody || '');
        bodyLoaded = true;
      }
      if (!evaluateFieldMatcher(rule.body, cachedBody)) {
        continue;
      }
    }

    // Erste inhaltlich passende Regel gewinnt strikt (kein Durchfallen zu späteren Regeln!)
    if (rule.targetLabelMissing) {
      return {
        decision: 'BLOCKED_MISSING_LABEL',
        rule: rule,
        message: incoming,
        ageHours: ageHours
      };
    }

    if (ageHours < rule.minAgeHours) {
      return {
        decision: 'TOO_YOUNG',
        rule: rule,
        message: incoming,
        ageHours: ageHours
      };
    }

    return {
      decision: 'APPLY',
      rule: rule,
      message: incoming,
      ageHours: ageHours
    };
  }

  return {
    decision: 'NO_MATCH',
    rule: null,
    message: incoming,
    ageHours: ageHours
  };
}

/**
 * Formatiert ein Alter in Stunden kompakt für das Log (z. B. „74,5 h“).
 *
 * @param {number} ageHours
 * @return {string}
 */
function formatDurationHours(ageHours) {
  var rounded = Math.round(ageHours * 10) / 10;
  return String(rounded).replace('.', ',') + ' h';
}

/**
 * Erstellt den Text für die gesammelte Fehler-/Warnungs-E-Mail.
 *
 * @param {Array<string>} warningMessages
 * @param {string} sheetUrl
 * @param {Date} runDate
 * @return {string}
 */
function buildErrorEmailBody(warningMessages, sheetUrl, runDate) {
  var lines = [
    'Hallo,',
    '',
    'beim automatischen Lauf von Gmail Autosort (' +
      runDate.toISOString().replace('T', ' ').slice(0, 19) +
      ' UTC) sind folgende Warnungen oder Fehler aufgetreten:',
    ''
  ];

  for (var i = 0; i < warningMessages.length; i++) {
    lines.push('• ' + warningMessages[i]);
  }

  lines.push('');
  lines.push('Betroffene E-Mails wurden aus Sicherheitsgründen NICHT verändert.');
  if (sheetUrl) {
    lines.push('Google Sheet öffnen: ' + sheetUrl);
  }
  lines.push('');
  lines.push('Tipp: Prüfe im Tab „Regeln“ die markierten Zeilen oder klicke im Menü auf „2. Gmail-Labels aktualisieren“.');

  return lines.join('\n');
}

/**
 * @param {number} n
 * @return {string}
 */
function padTwo_(n) {
  return n < 10 ? '0' + n : String(n);
}

// ----------------------------------------------------------------------------
// 4. AUSFÜHRUNGSSCHICHT (GMAIL + GOOGLE SHEETS + LOCKING + LOGGING)
// ----------------------------------------------------------------------------

/**
 * Hauptausführung für Dry-Run, manuellen Live-Lauf und täglichen Trigger.
 *
 * @param {boolean} isDryRun true = nichts verändern, nur simulieren & loggen
 * @param {boolean} isInteractive true = aus dem Sheet-Menü aufgerufen (UI-Alerts erlaubt)
 * @return {Object|null} Zusammenfassung des Laufs
 */
function executeAutosort_(isDryRun, isInteractive) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    if (isInteractive) {
      SpreadsheetApp.getUi().alert(
        'Läuft bereits',
        'Gmail Autosort wird gerade in einem anderen Prozess ausgeführt. Bitte warte kurz und versuche es erneut.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }
    return null;
  }

  var startTimeMs = Date.now();
  var runDate = new Date(startTimeMs);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logEntries = [];
  var warningMessages = [];
  var seenWarningKeys = {};

  function addUniqueWarning_(msg) {
    if (!seenWarningKeys[msg]) {
      seenWarningKeys[msg] = true;
      warningMessages.push(msg);
    }
  }

  var summary = {
    isDryRun: isDryRun,
    searchMode: 'Turbo-Suche (Gmail-Index)',
    scannedThreads: 0,
    movedCount: 0,
    deletedCount: 0,
    tooYoungCount: 0,
    unmatchedCount: 0,
    warningCount: 0,
    stoppedEarlyReason: ''
  };

  try {
    var rulesSheet = ss.getSheetByName(SHEET_NAMES.RULES);
    if (!rulesSheet) {
      var missingSheetMsg = 'Tab „' + SHEET_NAMES.RULES + '“ nicht gefunden. Bitte zuerst „1. Sheet einrichten (Setup)“ ausführen.';
      addUniqueWarning_(missingSheetMsg);
      if (isInteractive) {
        SpreadsheetApp.getUi().alert('Setup erforderlich', missingSheetMsg, SpreadsheetApp.getUi().ButtonSet.OK);
      }
      return null;
    }

    var settings = readSettings_(ss);
    var existingLabelsMap = getGmailLabelsMap_();
    var existingLabelNames = Object.keys(existingLabelsMap);

    var ruleRows = rulesSheet.getDataRange().getValues();
    var parsed = parseRules(ruleRows, existingLabelNames, settings.defaultMinAgeHours);
    var activeRules = parsed.rules;

    // Konfigurationswarnungen einmalig ins Log und für die Fehler-Mail aufnehmen
    for (var w = 0; w < parsed.warnings.length; w++) {
      var warn = parsed.warnings[w];
      addUniqueWarning_(warn.message);
      summary.warningCount++;
      logEntries.push({
        timestamp: runDate,
        mode: isDryRun ? 'DRY-RUN' : 'LIVE',
        status: 'WARNUNG',
        ruleRow: warn.rowNumber,
        targetLabel: '',
        from: '',
        subject: '',
        ageText: '',
        threadUrl: '',
        note: warn.message
      });
    }

    var runnableRules = activeRules.filter(function (r) {
      return !r.targetLabelMissing;
    });

    if (runnableRules.length === 0) {
      logEntries.push({
        timestamp: runDate,
        mode: isDryRun ? 'DRY-RUN' : 'LIVE',
        status: 'INFO',
        ruleRow: '',
        targetLabel: '',
        from: '',
        subject: '',
        ageText: '',
        threadUrl: '',
        note: 'Keine ausführbaren aktiven Regeln vorhanden – Lauf beendet.'
      });
      writeLogEntries_(ss, logEntries, settings.maxLogRows);
      if (!isDryRun && settings.sendErrorEmail && warningMessages.length > 0) {
        sendWarningEmail_(warningMessages, ss.getUrl(), runDate);
      }
      return summary;
    }

    var ownEmails = getOwnEmailAddresses_();
    var searchPlans = buildSearchPlans(runnableRules, settings);
    var queriesToRun = searchPlans.turboQueries.slice();
    if (searchPlans.needsFullScan && searchPlans.fullScanQuery) {
      queriesToRun.push(searchPlans.fullScanQuery);
    }

    if (searchPlans.turboQueries.length > 0 && !searchPlans.needsFullScan) {
      summary.searchMode = 'Turbo-Suche (Gmail-Index)';
    } else if (searchPlans.turboQueries.length > 0 && searchPlans.needsFullScan) {
      summary.searchMode = 'Turbo-Suche + Komplett-Scan (wegen Regex/Ausschluss-Regel)';
    } else {
      summary.searchMode = 'Komplett-Scan';
    }

    var hitIncrementsByRow = {}; // rowNumber -> { baseHits, added, lastDate }
    var seenThreadIds = {};
    var actionCount = 0;

    for (var q = 0; q < queriesToRun.length; q++) {
      if (summary.stoppedEarlyReason) {
        break;
      }

      var currentQuery = queriesToRun[q];
      var searchStart = 0;

      while (true) {
        if (Date.now() - startTimeMs >= MAX_RUNTIME_MS) {
          summary.stoppedEarlyReason = 'Zeitlimit-Schutz (~4,5 Min.) erreicht – Rest folgt beim nächsten Lauf.';
          break;
        }
        if (actionCount >= settings.maxThreadsPerRun) {
          summary.stoppedEarlyReason =
            'Maximalanzahl pro Durchlauf (' + settings.maxThreadsPerRun + ' Threads) erreicht – Rest folgt beim nächsten Lauf.';
          break;
        }

        var threads = GmailApp.search(currentQuery, searchStart, SEARCH_PAGE_SIZE);
        if (!threads || threads.length === 0) {
          break;
        }

        // Noch nicht gesehene Threads der aktuellen Seite sammeln
        var unseenThreads = [];
        var unseenIds = [];
        for (var u = 0; u < threads.length; u++) {
          var tid = threads[u].getId();
          if (!seenThreadIds[tid]) {
            seenThreadIds[tid] = true;
            unseenThreads.push(threads[u]);
            unseenIds.push(tid);
          }
        }

        // Alle Nachrichten der Seite in EINEM einzigen Batch-Abruf laden (~15x schneller!)
        var messagesBatch = [];
        if (unseenThreads.length > 0) {
          if (typeof GmailApp.getMessagesForThreads === 'function') {
            messagesBatch = GmailApp.getMessagesForThreads(unseenThreads);
          } else {
            for (var mIdx = 0; mIdx < unseenThreads.length; mIdx++) {
              messagesBatch.push(unseenThreads[mIdx].getMessages());
            }
          }
        }

        var removedFromInboxInPage = 0;

        for (var t = 0; t < unseenThreads.length; t++) {
          if (Date.now() - startTimeMs >= MAX_RUNTIME_MS) {
            summary.stoppedEarlyReason = 'Zeitlimit-Schutz (~4,5 Min.) erreicht – Rest folgt beim nächsten Lauf.';
            break;
          }
          if (actionCount >= settings.maxThreadsPerRun) {
            summary.stoppedEarlyReason =
              'Maximalanzahl pro Durchlauf (' + settings.maxThreadsPerRun + ' Threads) erreicht – Rest folgt beim nächsten Lauf.';
            break;
          }

          var thread = unseenThreads[t];
          var threadId = unseenIds[t];
          var rawMessages = messagesBatch[t] || [];
          summary.scannedThreads++;

          var built = buildThreadDataFromMessages_(threadId, rawMessages, thread);

          // Doppelter Stern-Schutz ohne extra RPC
          if (settings.skipStarred && built.hasStarred) {
            continue;
          }

          var evalResult = evaluateThreadAgainstRules(built.threadData, activeRules, startTimeMs, ownEmails);

          if (evalResult.decision === 'NO_INCOMING' || evalResult.decision === 'NO_MATCH') {
            summary.unmatchedCount++;
            continue;
          }

          if (evalResult.decision === 'TOO_YOUNG') {
            summary.tooYoungCount++;
            continue;
          }

          var matchedRule = evalResult.rule;
          var matchedMsg = evalResult.message;
          var threadUrl = 'https://mail.google.com/mail/u/0/#all/' + threadId;
          var ageText = formatDurationHours(evalResult.ageHours);

          if (evalResult.decision === 'BLOCKED_MISSING_LABEL') {
            summary.warningCount++;
            logEntries.push({
              timestamp: new Date(),
              mode: isDryRun ? 'DRY-RUN' : 'LIVE',
              status: 'WARNUNG',
              ruleRow: matchedRule.rowNumber,
              targetLabel: matchedRule.requestedLabel,
              from: matchedMsg.from,
              subject: matchedMsg.subject,
              ageText: ageText,
              threadUrl: threadUrl,
              note: 'Mail übersprungen: Ziel-Label existiert nicht in Gmail.'
            });
            continue;
          }

          // Entscheidung: APPLY (Verschieben oder Löschen)
          try {
            if (matchedRule.action === ACTIONS.MOVE) {
              var labelObj = existingLabelsMap[matchedRule.targetLabel];
              if (!labelObj) {
                var missingNowMsg =
                  'Zeile ' + matchedRule.rowNumber + ': Label „' + matchedRule.targetLabel + '“ nicht mehr in Gmail gefunden.';
                addUniqueWarning_(missingNowMsg);
                summary.warningCount++;
                logEntries.push({
                  timestamp: new Date(),
                  mode: isDryRun ? 'DRY-RUN' : 'LIVE',
                  status: 'WARNUNG',
                  ruleRow: matchedRule.rowNumber,
                  targetLabel: matchedRule.targetLabel,
                  from: matchedMsg.from,
                  subject: matchedMsg.subject,
                  ageText: ageText,
                  threadUrl: threadUrl,
                  note: missingNowMsg
                });
                continue;
              }

              if (!isDryRun) {
                // Erst labeln, dann archivieren -> bei Abbruch geht nichts im „Alle Nachrichten“-Bereich unter
                labelObj.addToThread(thread);
                thread.moveToArchive();
                removedFromInboxInPage++;
              }

              summary.movedCount++;
              actionCount++;
              logEntries.push({
                timestamp: new Date(),
                mode: isDryRun ? 'DRY-RUN' : 'LIVE',
                status: isDryRun ? 'VERSCHOBEN (Test)' : 'VERSCHOBEN',
                ruleRow: matchedRule.rowNumber,
                targetLabel: matchedRule.targetLabel,
                from: matchedMsg.from,
                subject: matchedMsg.subject,
                ageText: ageText,
                threadUrl: threadUrl,
                note: isDryRun ? 'Simulation – nicht verändert' : 'Gelabelt & archiviert'
              });
            } else if (matchedRule.action === ACTIONS.DELETE) {
              if (!isDryRun) {
                thread.moveToTrash();
                removedFromInboxInPage++;
              }

              summary.deletedCount++;
              actionCount++;
              logEntries.push({
                timestamp: new Date(),
                mode: isDryRun ? 'DRY-RUN' : 'LIVE',
                status: isDryRun ? 'GELÖSCHT (Test)' : 'GELÖSCHT',
                ruleRow: matchedRule.rowNumber,
                targetLabel: 'Papierkorb',
                from: matchedMsg.from,
                subject: matchedMsg.subject,
                ageText: ageText,
                threadUrl: threadUrl,
                note: isDryRun ? 'Simulation – nicht gelöscht' : 'In Papierkorb verschoben (30 Tage rettbar)'
              });
            }

            if (!isDryRun) {
              if (!hitIncrementsByRow[matchedRule.rowNumber]) {
                hitIncrementsByRow[matchedRule.rowNumber] = {
                  baseHits: matchedRule.existingHits,
                  added: 0,
                  lastDate: new Date()
                };
              }
              hitIncrementsByRow[matchedRule.rowNumber].added++;
              hitIncrementsByRow[matchedRule.rowNumber].lastDate = new Date();
            }
          } catch (actionErr) {
            var actionErrMsg =
              'Fehler bei Thread „' + matchedMsg.subject + '“ (Regel Zeile ' + matchedRule.rowNumber + '): ' + actionErr.message;
            addUniqueWarning_(actionErrMsg);
            summary.warningCount++;
            logEntries.push({
              timestamp: new Date(),
              mode: isDryRun ? 'DRY-RUN' : 'LIVE',
              status: 'FEHLER',
              ruleRow: matchedRule.rowNumber,
              targetLabel: matchedRule.targetLabel,
              from: matchedMsg.from,
              subject: matchedMsg.subject,
              ageText: ageText,
              threadUrl: threadUrl,
              note: actionErrMsg
            });
          }
        }

        if (summary.stoppedEarlyReason) {
          logEntries.push({
            timestamp: new Date(),
            mode: isDryRun ? 'DRY-RUN' : 'LIVE',
            status: 'INFO',
            ruleRow: '',
            targetLabel: '',
            from: '',
            subject: '',
            ageText: '',
            threadUrl: '',
            note: summary.stoppedEarlyReason
          });
          break;
        }

        if (threads.length < SEARCH_PAGE_SIZE) {
          break;
        }

        // Nur um die Threads weiterspringen, die tatsächlich noch im Posteingang liegen!
        // Dadurch wird bei LIVE-Mutationen kein einziger Thread übersprungen.
        searchStart += threads.length - removedFromInboxInPage;
      }
    }

    if (!isDryRun) {
      updateRuleStats_(rulesSheet, hitIncrementsByRow);
    }

    // Bei Dry-Run ohne Treffer trotzdem einen kurzen Info-Eintrag loggen, damit der Lauf sichtbar ist
    if (isDryRun && logEntries.length === 0) {
      logEntries.push({
        timestamp: new Date(),
        mode: 'DRY-RUN',
        status: 'INFO',
        ruleRow: '',
        targetLabel: '',
        from: '',
        subject: '',
        ageText: '',
        threadUrl: '',
        note:
          'Testlauf abgeschlossen: ' +
          summary.scannedThreads +
          ' Threads geprüft, 0 Treffer (' +
          summary.tooYoungCount +
          ' noch zu jung).'
      });
    }

    if (logEntries.length > 0) {
      writeLogEntries_(ss, logEntries, settings.maxLogRows);
    }

    if (!isDryRun && settings.sendErrorEmail && warningMessages.length > 0) {
      sendWarningEmail_(warningMessages, ss.getUrl(), runDate);
    }

    return summary;
  } catch (fatalErr) {
    var fatalMsg = 'Unerwarteter Fehler beim Lauf: ' + fatalErr.message;
    addUniqueWarning_(fatalMsg);
    summary.warningCount++;
    try {
      logEntries.push({
        timestamp: new Date(),
        mode: isDryRun ? 'DRY-RUN' : 'LIVE',
        status: 'FEHLER',
        ruleRow: '',
        targetLabel: '',
        from: '',
        subject: '',
        ageText: '',
        threadUrl: '',
        note: fatalMsg
      });
      writeLogEntries_(ss, logEntries, DEFAULT_SETTINGS.maxLogRows);
      if (!isDryRun) {
        sendWarningEmail_(warningMessages, ss.getUrl(), runDate);
      }
    } catch (innerErr) {
      Logger.log('Fehler beim Schreiben des Fehlerlogs: ' + innerErr.message);
    }
    if (isInteractive) {
      SpreadsheetApp.getUi().alert('Fehler', fatalMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return summary;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Wandelt bereits per Batch geladene GmailMessages in ein leichtgewichtiges
 * Datenobjekt um – ohne zusätzliche RPC-Aufrufe pro Thread.
 *
 * @param {string} threadId
 * @param {Array<GoogleAppsScript.Gmail.GmailMessage>} rawMessages
 * @param {GoogleAppsScript.Gmail.GmailThread} thread Fallback für Metadaten
 * @return {{threadData: Object, hasStarred: boolean}}
 */
function buildThreadDataFromMessages_(threadId, rawMessages, thread) {
  var messages = [];
  var maxDateMs = 0;
  var hasStarred = false;
  var checkedStarredViaMessages = false;

  for (var i = 0; i < rawMessages.length; i++) {
    (function (msg) {
      if (typeof msg.getDate === 'function') {
        var msgDate = msg.getDate();
        if (msgDate) {
          var ms = msgDate.getTime();
          if (ms > maxDateMs) {
            maxDateMs = ms;
          }
        }
      }
      if (typeof msg.isStarred === 'function') {
        checkedStarredViaMessages = true;
        if (msg.isStarred()) {
          hasStarred = true;
        }
      }
      messages.push({
        from: msg.getFrom(),
        subject: msg.getSubject(),
        to: msg.getTo(),
        cc: msg.getCc(),
        isDraft: msg.isDraft(),
        isInTrash: msg.isInTrash(),
        getPlainBody: function () {
          return msg.getPlainBody();
        }
      });
    })(rawMessages[i]);
  }

  if (maxDateMs === 0) {
    maxDateMs = thread.getLastMessageDate().getTime();
  }
  if (!checkedStarredViaMessages) {
    hasStarred = thread.hasStarredMessages();
  }

  return {
    threadData: {
      id: threadId,
      lastMessageDateMs: maxDateMs,
      messages: messages
    },
    hasStarred: hasStarred
  };
}

/**
 * Liest alle eigenen E-Mail-Adressen (Hauptadresse + Gmail-Aliase) aus.
 *
 * @return {Array<string>}
 */
function getOwnEmailAddresses_() {
  var addresses = [];
  try {
    var active = Session.getActiveUser().getEmail();
    if (active) {
      addresses.push(active.toLowerCase());
    }
  } catch (e) {}

  try {
    var effective = Session.getEffectiveUser().getEmail();
    if (effective && addresses.indexOf(effective.toLowerCase()) === -1) {
      addresses.push(effective.toLowerCase());
    }
  } catch (e) {}

  try {
    var aliases = GmailApp.getAliases();
    for (var i = 0; i < aliases.length; i++) {
      var alias = String(aliases[i] || '').trim().toLowerCase();
      if (alias && addresses.indexOf(alias) === -1) {
        addresses.push(alias);
      }
    }
  } catch (e) {}

  return addresses;
}

/**
 * Liefert eine Map { labelName: GmailLabel } aller existierenden Benutzer-Labels.
 *
 * @return {Object}
 */
function getGmailLabelsMap_() {
  var userLabels = GmailApp.getUserLabels();
  var map = {};
  for (var i = 0; i < userLabels.length; i++) {
    map[userLabels[i].getName()] = userLabels[i];
  }
  return map;
}

/**
 * Liefert alle Gmail-Label-Namen alphabetisch sortiert.
 *
 * @return {Array<string>}
 */
function getSortedGmailLabelNames_() {
  var names = Object.keys(getGmailLabelsMap_());
  names.sort(function (a, b) {
    return a.localeCompare(b, 'de', { sensitivity: 'base' });
  });
  return names;
}

/**
 * Liest die Einstellungen aus dem Tab „Einstellungen“.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Object}
 */
function readSettings_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet) {
    return parseSettingsMap([]);
  }
  return parseSettingsMap(sheet.getDataRange().getValues());
}

/**
 * Aktualisiert Trefferzähler & Zuletzt-genutzt-Spalten gebündelt nach einem Live-Lauf.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} rulesSheet
 * @param {Object} hitIncrementsByRow
 */
function updateRuleStats_(rulesSheet, hitIncrementsByRow) {
  var rowNumbers = Object.keys(hitIncrementsByRow);
  for (var i = 0; i < rowNumbers.length; i++) {
    var rowNum = Number(rowNumbers[i]);
    var info = hitIncrementsByRow[rowNum];
    var newCount = info.baseHits + info.added;
    rulesSheet
      .getRange(rowNum, RULE_COL.HITS + 1, 1, 2)
      .setValues([[newCount, info.lastDate]]);
  }
}

/**
 * Schreibt neue Log-Einträge oben in den Tab „Log“ (neueste zuerst) inkl. klickbarer
 * Gmail-Links (sprachunabhängig via RichTextValue) und begrenzt auf maxLogRows.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Array<Object>} entries
 * @param {number} maxLogRows
 */
function writeLogEntries_(ss, entries, maxLogRows) {
  if (!entries || entries.length === 0) {
    return;
  }

  var logSheet = ss.getSheetByName(SHEET_NAMES.LOG);
  if (!logSheet) {
    logSheet = setupLogSheet_(ss);
  }

  // Neueste Einträge ganz oben anzeigen
  var ordered = entries.slice().reverse();
  var values = [];
  var linkRichTexts = [];
  var backgrounds = [];

  for (var i = 0; i < ordered.length; i++) {
    var e = ordered[i];
    values.push([
      e.timestamp,
      e.mode,
      e.status,
      e.ruleRow,
      e.targetLabel,
      e.from,
      e.subject,
      e.ageText,
      e.threadUrl ? 'Mail öffnen' : '',
      e.note
    ]);

    if (e.threadUrl) {
      linkRichTexts.push([
        SpreadsheetApp.newRichTextValue()
          .setText('Mail öffnen')
          .setLinkUrl(e.threadUrl)
          .build()
      ]);
    } else {
      linkRichTexts.push([SpreadsheetApp.newRichTextValue().setText('').build()]);
    }

    var rowColor = getLogRowBackground_(e.status);
    backgrounds.push([
      rowColor,
      rowColor,
      rowColor,
      rowColor,
      rowColor,
      rowColor,
      rowColor,
      rowColor,
      rowColor,
      rowColor
    ]);
  }

  logSheet.insertRowsAfter(1, ordered.length);
  var targetRange = logSheet.getRange(2, 1, ordered.length, LOG_HEADERS.length);
  targetRange.setValues(values);
  targetRange.setFontWeight('normal');
  targetRange.setFontColor('#1f2937');
  targetRange.setBackgrounds(backgrounds);
  targetRange.setVerticalAlignment('middle');

  // Zeitstempel-Format
  logSheet.getRange(2, 1, ordered.length, 1).setNumberFormat('dd.MM.yyyy HH:mm:ss');
  // Klickbare Mail-Links (funktioniert in DE- und EN-Sheets ohne Formel-Trennzeichen-Fehler)
  logSheet.getRange(2, 9, ordered.length, 1).setRichTextValues(linkRichTexts);

  // Alte Einträge am Ende abschneiden
  var limit = Math.max(10, maxLogRows || DEFAULT_SETTINGS.maxLogRows);
  var totalDataRows = logSheet.getLastRow() - 1;
  if (totalDataRows > limit) {
    var excess = totalDataRows - limit;
    logSheet.deleteRows(limit + 2, excess);
  }
}

/**
 * Dezente Hintergrundfarbe je Log-Status für schnelle Lesbarkeit.
 *
 * @param {string} status
 * @return {string}
 */
function getLogRowBackground_(status) {
  if (status === 'FEHLER') {
    return '#fee2e2';
  }
  if (status === 'WARNUNG') {
    return '#fef3c7';
  }
  if (status === 'GELÖSCHT' || status === 'GELÖSCHT (Test)') {
    return '#ffedd5';
  }
  if (status === 'VERSCHOBEN' || status === 'VERSCHOBEN (Test)') {
    return '#dcfce7';
  }
  return '#f3f4f6';
}

/**
 * Versendet eine gesammelte Warn-E-Mail an das eigene Konto.
 *
 * @param {Array<string>} warningMessages
 * @param {string} sheetUrl
 * @param {Date} runDate
 */
function sendWarningEmail_(warningMessages, sheetUrl, runDate) {
  var recipient = '';
  try {
    recipient = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  } catch (e) {}

  if (!recipient) {
    return;
  }

  var subject = '[Gmail Autosort] Warnung/Fehler beim Sortierlauf (' + warningMessages.length + ')';
  var body = buildErrorEmailBody(warningMessages, sheetUrl, runDate);
  GmailApp.sendEmail(recipient, subject, body);
}

/**
 * Löscht alle vorhandenen Trigger des täglichen Autosort-Handlers.
 *
 * @return {number} Anzahl gelöschter Trigger
 */
function deleteDailyTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === DAILY_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  return removed;
}

/**
 * Zeigt nach einem manuellen Lauf (Dry-Run oder Live) eine klare Zusammenfassung an.
 *
 * @param {Object} summary
 * @param {boolean} isDryRun
 */
function showRunSummaryDialog_(summary, isDryRun) {
  var title = isDryRun ? 'Testlauf (Dry-Run) abgeschlossen' : 'Sortierung (Live) abgeschlossen';
  var lines = [
    isDryRun
      ? 'Es wurden KEINE E-Mails verändert. Alle geplanten Aktionen stehen im Tab „Log“.'
      : 'Die Sortierung wurde durchgeführt. Details stehen im Tab „Log“.',
    '',
    '• Suchmodus: ' + summary.searchMode,
    '• Geprüfte Threads: ' + summary.scannedThreads,
    '• ' + (isDryRun ? 'Würden verschoben: ' : 'Verschoben: ') + summary.movedCount,
    '• ' + (isDryRun ? 'Würden gelöscht (Papierkorb): ' : 'Gelöscht (Papierkorb): ') + summary.deletedCount,
    '• Noch zu jung (warten im Posteingang): ' + summary.tooYoungCount,
    '• Ohne passende Regel: ' + summary.unmatchedCount
  ];

  if (summary.warningCount > 0) {
    lines.push('• Warnungen/Fehler: ' + summary.warningCount + ' (siehe Tab „Log“)');
  }
  if (summary.stoppedEarlyReason) {
    lines.push('');
    lines.push('Hinweis: ' + summary.stoppedEarlyReason);
  }

  SpreadsheetApp.getUi().alert(title, lines.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

// ----------------------------------------------------------------------------
// 5. SHEET-SETUP & „ANLEITUNG & LEGENDE“ (FÜR DUMMIES)
// ----------------------------------------------------------------------------

/**
 * Erstellt/formatiert den Tab „Regeln“ und fügt bei Erstanlage 3 pausierte Beispiele ein.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function setupRulesSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.RULES);
  var isNew = false;

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.RULES, 0);
    isNew = true;
  }

  var hasData = sheet.getLastRow() > 1;

  // Kopfzeile immer sauber setzen
  var headerRange = sheet.getRange(1, 1, 1, RULE_HEADERS.length);
  headerRange.setValues([RULE_HEADERS]);
  headerRange.setBackground('#1e3a8a');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  headerRange.setHorizontalAlignment('left');
  headerRange.setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);
  sheet.setFrozenRows(1);

  // Hilfreiche Kommentare direkt an den Spaltenüberschriften
  var headerNotes = [
    'Haken setzen = Regel aktiv.\nHaken raus = Regel pausiert.',
    'Sucht im Absender (Name & E-Mail).\nBeispiele:\namazon\namazon | amzn\namazon | !werbung',
    'Sucht in der Betreffzeile.\nBeispiele:\nrechnung | quittung\n!newsletter',
    'Sucht in An (To) und CC.\nBeispiel:\nmeinname+shop@gmail.com',
    'Sucht im Nachrichtentext.\nNur ausfüllen, wenn Absender/Betreff nicht reichen.',
    'Optional! Leer = Standard 72h aus „Einstellungen“.\nZahlen in Stunden, z. B. 24 oder 168.',
    'Verschieben = Label setzen + aus Posteingang archivieren.\nLöschen = in den Papierkorb (30 Tage rettbar).',
    'Muss in Gmail bereits existieren!\nÜber Menü „2. Gmail-Labels aktualisieren“ ins Dropdown laden.\nBei „Löschen“ leer lassen.',
    'Wird im Live-Betrieb automatisch hochgezählt.',
    'Zeitpunkt des letzten Live-Treffers (automatisch).',
    'Dein eigener Kommentar (wird vom Skript ignoriert).'
  ];
  headerRange.setNotes([headerNotes]);

  // Bei neuer/leerer Tabelle 3 anschauliche, aber inaktive Beispielzeilen anlegen
  if (isNew || !hasData) {
    var examples = [
      [
        false,
        'amazon',
        'rechnung | quittung',
        '',
        '',
        '',
        ACTIONS.MOVE,
        'Finanzen/Rechnungen',
        0,
        '',
        'BEISPIEL 1 (deaktiviert): Spezielle Regel OBEN – Amazon-Rechnungen zuerst abfangen'
      ],
      [
        false,
        'amazon | amzn',
        '!werbung',
        '',
        '',
        '',
        ACTIONS.MOVE,
        'Shopping/Amazon',
        0,
        '',
        'BEISPIEL 2 (deaktiviert): Allgemeine Amazon-Regel DARUNTER (ohne Werbung)'
      ],
      [
        false,
        'newsletter@ | noreply@angebote',
        'sale | rabatt | gutschein',
        '',
        '',
        24,
        ACTIONS.DELETE,
        '',
        0,
        '',
        'BEISPIEL 3 (deaktiviert): Werbung schon nach 24h in den Papierkorb'
      ]
    ];
    sheet.getRange(2, 1, examples.length, RULE_HEADERS.length).setValues(examples);
  }

  // Spaltenbreiten für angenehme Lesbarkeit
  var widths = [65, 180, 180, 160, 160, 110, 120, 185, 75, 145, 280];
  for (var c = 0; c < widths.length; c++) {
    sheet.setColumnWidth(c + 1, widths[c]);
  }

  // Zahlen- und Datumsformate für die Statistik-Spalten
  var rowCount = getValidationRowCount_(sheet);
  sheet.getRange(2, RULE_COL.MIN_AGE_HOURS + 1, rowCount, 1).setNumberFormat('0.##');
  sheet.getRange(2, RULE_COL.HITS + 1, rowCount, 1).setNumberFormat('0');
  sheet.getRange(2, RULE_COL.LAST_USED + 1, rowCount, 1).setNumberFormat('dd.MM.yyyy HH:mm');
  sheet.getRange(2, RULE_COL.HITS + 1, rowCount, 2).setBackground('#f8fafc');

  return sheet;
}

/**
 * Liefert eine sichere Zeilenanzahl für Formatierungen und Validierungen ab Zeile 2.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {number}
 */
function getValidationRowCount_(sheet) {
  var maxRows = sheet.getMaxRows();
  if (maxRows <= 1) {
    sheet.insertRowsAfter(1, RULE_VALIDATION_ROWS);
    return RULE_VALIDATION_ROWS;
  }
  return Math.min(RULE_VALIDATION_ROWS, maxRows - 1);
}

/**
 * Setzt Checkboxen und Dropdown-Validierungen im Tab „Regeln“.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} rulesSheet
 * @param {Array<string>} labelNames
 */
function applyRulesSheetValidations_(rulesSheet, labelNames) {
  var rowCount = getValidationRowCount_(rulesSheet);

  // Spalte A: Aktiv-Checkboxen
  var checkboxValidation = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  rulesSheet.getRange(2, RULE_COL.ACTIVE + 1, rowCount, 1).setDataValidation(checkboxValidation);

  // Spalte G: Aktion-Dropdown (strikte Liste)
  var actionValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList([ACTIONS.MOVE, ACTIONS.DELETE], true)
    .setAllowInvalid(false)
    .build();
  rulesSheet.getRange(2, RULE_COL.ACTION + 1, rowCount, 1).setDataValidation(actionValidation);

  // Spalte H: Ziel-Label-Dropdown aus echten Gmail-Labels (Warnung bei Tippfehler)
  var labelRange = rulesSheet.getRange(2, RULE_COL.TARGET_LABEL + 1, rowCount, 1);
  if (labelNames && labelNames.length > 0) {
    var labelValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(labelNames, true)
      .setAllowInvalid(true)
      .setHelpText('Wähle ein existierendes Gmail-Label. Neue Labels zuerst in Gmail anlegen und dann „2. Gmail-Labels aktualisieren“ klicken.')
      .build();
    labelRange.setDataValidation(labelValidation);
  } else {
    labelRange.clearDataValidations();
  }
}

/**
 * Erstellt oder aktualisiert den ausführlichen „Anleitung & Legende“-Tab (für Dummies).
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function setupLegendSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.LEGEND);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.LEGEND, Math.min(1, ss.getSheets().length));
  } else {
    sheet.clear();
    if (sheet.getMaxRows() > 0 && sheet.getMaxColumns() > 0) {
      sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
    }
  }

  var rows = [];
  var styles = []; // { row: 1-based, type: 'title'|'subtitle'|'section'|'tableHeader'|'row'|'tip'|'spacer' }

  function pushRow_(cols, styleType) {
    var padded = [cols[0] || '', cols[1] || '', cols[2] || '', cols[3] || '', cols[4] || ''];
    rows.push(padded);
    styles.push({ row: rows.length, type: styleType });
  }

  // --- KOPFBEREICH ---
  pushRow_(['GMAIL AUTOSORT – ANLEITUNG & LEGENDE (FÜR DUMMIES)', '', '', '', ''], 'title');
  pushRow_(
    [
      'Kurz erklärt: Dieses Sheet sortiert deinen Gmail-Posteingang automatisch einmal pro Tag. Du schreibst im Tab „Regeln“ auf, welche Mails wohin sollen – neue Mails bleiben standardmäßig erst einmal 72 Stunden (3 Tage) in Ruhe im Posteingang liegen.',
      '',
      '',
      '',
      ''
    ],
    'subtitle'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 1: SCHNELLSTART ---
  pushRow_(['1. SCHNELLSTART IN 5 SCHRITTEN (EINMALIG EINRICHTEN)', '', '', '', ''], 'section');
  pushRow_(['Schritt', 'Was du klickst / machst', 'Warum das wichtig ist', '', ''], 'tableHeader');
  pushRow_(
    [
      'Schritt 1',
      'Oben im Menü: „Gmail Autosort“ → „2. Gmail-Labels aktualisieren“',
      'Lädt alle deine echten Gmail-Ordner/Labels ins Dropdown, damit du dich nicht vertippen kannst.',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Schritt 2',
      'Wechsle in den Tab „Regeln“, trage deine Regeln ein und setze links den Haken bei „Aktiv“.',
      'Nur angehakte Zeilen laufen. Die 3 Beispielzeilen sind deaktiviert – du kannst sie einfach überschreiben oder löschen.',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Schritt 3',
      'Menü: „3. Testlauf starten (Dry-Run)“ klicken und danach in den Tab „Log“ schauen.',
      '100 % sicherer Probelauf! Es wird KEINE einzige Mail verschoben oder gelöscht – du siehst vorher genau, was passieren würde.',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Schritt 4',
      'Im Tab „Einstellungen“ prüfen, um welche Uhrzeit sortiert werden soll (Standard: 3 = zwischen 03:00 und 04:00 Uhr).',
      'Hier kannst du auch die 72-Stunden-Frist oder andere Grenzen jederzeit ohne Code ändern.',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Schritt 5',
      'Menü: „5. Täglichen Trigger einrichten“ klicken.',
      'Fertig! Ab jetzt räumt Gmail Autosort jeden Tag automatisch im Hintergrund auf.',
      '',
      ''
    ],
    'row'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 2: MENÜ-BEFEHLE ---
  pushRow_(['2. ALLE MENÜ-BEFEHLE OBEN IN DER LEISTE („GMAIL AUTOSORT“)', '', '', '', ''], 'section');
  pushRow_(['Menü-Befehl', 'Was passiert beim Klick?', 'Verändert Mails?', 'Wann brauchst du das?', ''], 'tableHeader');
  pushRow_(
    [
      '1. Sheet einrichten (Setup)',
      'Legt alle 4 Tabs, Überschriften, Dropdowns und diese Legende an. Bestehende Regeln/Logs bleiben erhalten.',
      'Nein',
      'Einmal am Anfang (oder wenn du die Legende neu aufbauen willst).',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '2. Gmail-Labels aktualisieren',
      'Liest alle deine aktuellen Gmail-Labels aus und füllt damit das Dropdown in Spalte „Ziel-Label“.',
      'Nein',
      'Immer, wenn du in Gmail einen neuen Ordner / ein neues Label angelegt hast.',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '3. Testlauf starten (Dry-Run)',
      'Prüft deinen Posteingang mit deinen Regeln und schreibt alle Treffer ins „Log“, ohne etwas anzufassen.',
      'NEIN (100 % sicher)',
      'Immer nach dem Anlegen neuer Regeln – besonders bei „Löschen“-Regeln!',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '4. Jetzt sortieren (Live)',
      'Startet die echte Sortierung sofort (nach kurzer Sicherheitsabfrage).',
      'JA',
      'Wenn du nicht bis morgen warten willst oder einen großen Posteingang schrittweise aufräumst.',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '5. Täglichen Trigger einrichten',
      'Aktiviert die tägliche Automatik zur Uhrzeit aus dem Tab „Einstellungen“.',
      'Ab Auslösung JA',
      'Einmal zur Aktivierung – und erneut, falls du die Uhrzeit in „Einstellungen“ änderst.',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '6. Täglichen Trigger entfernen',
      'Schaltet die tägliche Automatik wieder aus. Deine Regeln bleiben gespeichert.',
      'Nein',
      'Wenn du das Skript pausieren oder deaktivieren möchtest.',
      ''
    ],
    'row'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 3: SPALTEN IM TAB REGELN ---
  pushRow_(['3. SPALTEN IM TAB „REGELN“ – WAS GEHÖRT WO REIN?', '', '', '', ''], 'section');
  pushRow_(['Spalte', 'Pflicht?', 'Einfache Erklärung', 'Beispiel-Eintrag', ''], 'tableHeader');
  pushRow_(
    ['Aktiv', 'Ja (Haken)', 'Haken rein = Regel läuft. Haken raus = Regel schläft (praktisch zum kurz Pausieren).', '☑', ''],
    'row'
  );
  pushRow_(
    ['Absender', 'Optional*', 'Prüft Name & E-Mail-Adresse des Absenders (Feld „Von / From“).', 'amazon | amzn', ''],
    'row'
  );
  pushRow_(
    ['Betreff', 'Optional*', 'Prüft die Betreffzeile der E-Mail.', 'rechnung | quittung', ''],
    'row'
  );
  pushRow_(
    ['Empfänger', 'Optional*', 'Prüft „An“ (To) und „CC“. Ideal für Plus-Adressen oder bestimmte Verteiler.', 'ich+newsletter@gmail.com', ''],
    'row'
  );
  pushRow_(
    ['Text', 'Optional*', 'Prüft den eigentlichen Nachrichtentext. Nur füllen, wenn Absender/Betreff nicht ausreichen.', 'kundennummer 12345', ''],
    'row'
  );
  pushRow_(
    [
      'Min. Alter (h)',
      'Optional',
      'Leer lassen = Standard 72 Stunden (aus „Einstellungen“). Zahl eintragen für Ausnahmen (z. B. 24 = nach 1 Tag, 168 = nach 7 Tagen, 0 = sofort beim nächsten Lauf).',
      'leer (= 72h) oder 24',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Aktion',
      'Ja (Dropdown)',
      '„Verschieben“ = Gmail-Label setzen + aus dem Posteingang archivieren (wie ein Ordner). „Löschen“ = in den Papierkorb (dort noch 30 Tage rettbar!).',
      'Verschieben',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Ziel-Label',
      'Bei „Verschieben“',
      'Wähle deinen Gmail-Ordner aus dem Dropdown. Unterordner heißen z. B. „Shopping/Amazon“. Bei „Löschen“ einfach leer lassen.',
      'Shopping/Amazon',
      ''
    ],
    'row'
  );
  pushRow_(
    ['Treffer', 'Automatisch', 'Zählt mit, wie oft die Regel im Live-Betrieb gegriffen hat. Nicht von Hand ändern.', '14', ''],
    'row'
  );
  pushRow_(
    ['Zuletzt genutzt', 'Automatisch', 'Datum des letzten Live-Treffers – so erkennst du Regeln, die nie mehr gebraucht werden.', '26.12.2026 03:04', ''],
    'row'
  );
  pushRow_(
    ['Notiz', 'Optional', 'Dein persönlicher Merkzettel zur Regel. Das Skript liest diese Spalte nicht.', 'Alle Amazon-Bestellungen', ''],
    'row'
  );
  pushRow_(
    [
      'WICHTIG (*): Mindestens EINE der vier Suchspalten (Absender, Betreff, Empfänger, Text) muss ausgefüllt sein – sonst wird die Zeile aus Sicherheitsgründen ignoriert.',
      '',
      '',
      '',
      ''
    ],
    'tip'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 4: SUCH-BEFEHLE & SONDERZEICHEN ---
  pushRow_(['4. SUCH-BEFEHLE & SONDERZEICHEN (SPICKZETTEL)', '', '', '', ''], 'section');
  pushRow_(['Zeichen / Befehl', 'Bedeutung', 'Beispiel in einer Zelle', 'Findet z. B. …', 'Findet NICHT …'], 'tableHeader');
  pushRow_(
    ['Normaler Text', '„enthält“ – Groß-/Kleinschreibung ist völlig egal!', 'amazon', 'auto-confirm@amazon.de, Amazon.de', 'ebay@ebay.de'],
    'row'
  );
  pushRow_(
    ['|  (Senkrechter Strich)', 'ODER – mindestens EIN Begriff muss passen', 'amazon | amzn | prime', 'versand@amzn.to, Amazon Prime', 'otto.de'],
    'row'
  );
  pushRow_(
    ['!  (Ausrufezeichen davor)', 'NICHT / Ausschluss – dieser Begriff darf NICHT vorkommen', '!werbung', 'Ihre Bestellung #42', 'Unsere Werbung für Sie'],
    'row'
  );
  pushRow_(
    ['Kombination mit | und !', 'Mindestens ein normaler Begriff passt UND kein !-Begriff kommt vor', 'amazon | amzn | !angebote', 'Amazon Versandbestätigung', 'Amazon Angebote der Woche'],
    'row'
  );
  pushRow_(
    ['Mehrere Spalten in einer Zeile', 'UND – ALLE ausgefüllten Spalten der Zeile müssen gleichzeitig passen (leere Spalten werden ignoriert)', 'Absender: amazon UND Betreff: rechnung', 'Mail von Amazon mit „Rechnung“ im Betreff', 'Amazon-Mail ohne „Rechnung“'],
    'row'
  );
  pushRow_(
    ['/muster/  (Profi-Modus)', 'Regulärer Ausdruck (Regex, Groß-/Kleinschreibung egal). Mit !/muster/ auch als Ausschluss nutzbar.', '/bestellung\\s+#\\d+/', 'Bestellung #98765', 'Bestellung offen'],
    'row'
  );
  pushRow_(
    [
      'Tipp zur Tastatur: Den senkrechten Strich „|“ tippst du auf deutschen Windows-Tastaturen mit AltGr + < (links neben Y), auf dem Mac mit Option + 7.',
      '',
      '',
      '',
      ''
    ],
    'tip'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 5: GOLDENE REGELN & SICHERHEITSNETZ ---
  pushRow_(['5. GOLDENE REGELN & SICHERHEITSNETZ (DAS SOLLTEST DU WISSEN)', '', '', '', ''], 'section');
  pushRow_(['Regel / Schutz', 'Wie es funktioniert', '', '', ''], 'tableHeader');
  pushRow_(
    [
      '1. Reihenfolge von OBEN nach UNTEN',
      'Die ERSTE passende Regel gewinnt – alle Regeln darunter werden für diese Mail nicht mehr geprüft. Schreib deshalb spezielle Regeln immer OBEN hin (z. B. „amazon + rechnung“) und allgemeine Regeln UNTEN (z. B. nur „amazon“).',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '2. 72-Stunden-Frist & Antworten',
      'Standardmäßig werden nur Mails sortiert, die mindestens 72 Stunden alt sind. Bei einer Unterhaltung (Thread) zählt immer die ALLERLETZTE Nachricht – antwortet jemand, startet der 72h-Timer automatisch von vorn!',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '3. Spezielle Regel wartet geduldig',
      'Passt eine obere Regel (z. B. mit 168h Alter), ist die Mail aber erst 80h alt, bleibt sie brav im Posteingang liegen und rutscht NICHT in eine allgemeinere 72h-Regel weiter unten durch.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '4. Sterne sind heilig (⭐)',
      'E-Mails mit Stern im Posteingang werden standardmäßig NIE verschoben und NIE gelöscht. Perfekt, um wichtige Mails festzupinnen!',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '5. Tippfehler-Schutz bei Labels',
      'Das Skript legt KEINE neuen Gmail-Labels an. Wenn ein Ziel-Label nicht in Gmail existiert (z. B. Tippfehler „Amazn“), wird die Mail nicht angefasst – stattdessen siehst du eine Warnung im „Log“ und bekommst eine kurze Warn-Mail.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '6. Papierkorb statt endgültig weg',
      'Die Aktion „Löschen“ verschiebt Mails in den Gmail-Papierkorb. Dort liegen sie noch 30 Tage und lassen sich über den Link „Mail öffnen“ im Tab „Log“ mit 1 Klick wiederfinden.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '7. Gelesen / Ungelesen bleibt erhalten',
      'Verschobene Mails behalten ihren Status – ungelesene Mails bleiben im Zielordner ungelesen, damit du dort nichts übersiehst.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '8. Eigene Mails & Entwürfe geschützt',
      'Geprüft wird pro Unterhaltung immer die neueste EINGEHENDE Nachricht. Deine eigenen gesendeten Antworten, Notizen an dich selbst und Entwürfe werden ignoriert.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      '9. Großer Posteingang (Turbo-Suche & Zeitlimit)',
      'Dank Turbo-Suche fragt das Skript direkt den schnellen Gmail-Suchindex nach deinen Regeln ab (durchsucht selbst tausende Mails in Sekunden). Pro Durchlauf werden maximal 200 Treffer (in „Einstellungen“ änderbar) bzw. ca. 4,5 Minuten bearbeitet – der Rest folgt am nächsten Tag oder per Klick auf „4. Jetzt sortieren (Live)“.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 6: KONKRETE BEISPIELE ---
  pushRow_(['6. BEISPIEL-REGELN ZUM DIREKT NACHMACHEN', '', '', '', ''], 'section');
  pushRow_(['Ziel', 'Absender', 'Betreff', 'Min. Alter (h) / Aktion', 'Ziel-Label'], 'tableHeader');
  pushRow_(
    ['Amazon-Rechnungen nach Finanzen (oben!)', 'amazon', 'rechnung | quittung', 'leer (= 72h) → Verschieben', 'Finanzen/Rechnungen'],
    'row'
  );
  pushRow_(
    ['Restliche Amazon-Mails nach Shopping (darunter!)', 'amazon | amzn', '!werbung', 'leer (= 72h) → Verschieben', 'Shopping/Amazon'],
    'row'
  );
  pushRow_(
    ['Shop-Newsletter schon nach 1 Tag löschen', 'newsletter@ | promo@', 'rabatt | sale | gutschein', '24 → Löschen', '(leer lassen)'],
    'row'
  );
  pushRow_(
    ['Paket-Tracking nach 7 Tagen archivieren', 'dhl | hermes | dpd | ups', 'sendung | paket | zustellung', '168 → Verschieben', 'Shopping/Pakete'],
    'row'
  );
  pushRow_(
    ['Alles von einer Firma außer Support-Tickets', '@beispielshop.de', '!ticket | !reklamation', 'leer (= 72h) → Verschieben', 'Shopping/Beispielshop'],
    'row'
  );
  pushRow_(['', '', '', '', ''], 'spacer');

  // --- ABSCHNITT 7: PROBLEMLÖSUNG ---
  pushRow_(['7. WENN MAL ETWAS NICHT KLAPPT (TROUBLESHOOTING)', '', '', '', ''], 'section');
  pushRow_(['Problem', 'Wahrscheinlichste Ursache & Lösung', '', '', ''], 'tableHeader');
  pushRow_(
    [
      'Warnung „Label existiert nicht in Gmail“',
      'Lege den Ordner zuerst in Gmail an, klicke dann im Menü auf „2. Gmail-Labels aktualisieren“ und wähle das Label aus dem Dropdown.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Eine Mail wird einfach nicht verschoben',
      'Checkliste: 1) Ist links der Haken bei „Aktiv“ gesetzt? 2) Ist die letzte Nachricht der Mail schon mindestens 72 Stunden alt? 3) Hat die Mail einen Stern? 4) Liegt sie überhaupt noch im Posteingang? 5) Greift vielleicht eine andere Regel weiter oben?',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Google zeigt beim ersten Start „App nicht verifiziert“',
      'Völlig normal bei selbst eingefügten Apps-Script-Skripten (das Skript gehört nur dir!). Klicke auf „Erweitert“ → „Zu [Projektname] wechseln (unsicher)“ → „Zulassen“.',
      '',
      '',
      ''
    ],
    'row'
  );
  pushRow_(
    [
      'Das Menü „Gmail Autosort“ erscheint nicht',
      'Lade die Google-Sheets-Seite im Browser einmal komplett neu (F5) und warte 3–5 Sekunden.',
      '',
      '',
      ''
    ],
    'row'
  );

  // Alle Werte auf einmal ins Sheet schreiben
  sheet.getRange(1, 1, rows.length, 5).setValues(rows);

  // Spaltenbreiten & Standard-Formatierung
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 240);
  sheet.setColumnWidth(3, 270);
  sheet.setColumnWidth(4, 210);
  sheet.setColumnWidth(5, 190);

  var fullRange = sheet.getRange(1, 1, rows.length, 5);
  fullRange.setWrap(true);
  fullRange.setVerticalAlignment('top');
  fullRange.setFontFamily('Arial');
  fullRange.setFontSize(10);
  fullRange.setFontColor('#1f2937');

  // Zeilenstile anwenden
  var dataRowCounter = 0;
  for (var s = 0; s < styles.length; s++) {
    var st = styles[s];
    var r = st.row;
    var rowRange = sheet.getRange(r, 1, 1, 5);

    if (st.type === 'title') {
      rowRange.merge();
      rowRange.setBackground('#0f172a');
      rowRange.setFontColor('#ffffff');
      rowRange.setFontSize(14);
      rowRange.setFontWeight('bold');
      rowRange.setVerticalAlignment('middle');
      sheet.setRowHeight(r, 38);
    } else if (st.type === 'subtitle') {
      rowRange.merge();
      rowRange.setBackground('#eff6ff');
      rowRange.setFontColor('#1e3a8a');
      rowRange.setFontSize(10);
      rowRange.setVerticalAlignment('middle');
      sheet.setRowHeight(r, 42);
    } else if (st.type === 'section') {
      rowRange.merge();
      rowRange.setBackground('#1e40af');
      rowRange.setFontColor('#ffffff');
      rowRange.setFontSize(11);
      rowRange.setFontWeight('bold');
      rowRange.setVerticalAlignment('middle');
      sheet.setRowHeight(r, 28);
      dataRowCounter = 0;
    } else if (st.type === 'tableHeader') {
      // Zellen zusammenführen, wenn rechte Spalten leer sind (z. B. 2- oder 3-spaltige Tabellen)
      mergeTrailingEmptyCells_(sheet, r, rows[r - 1]);
      rowRange.setBackground('#dbeafe');
      rowRange.setFontColor('#1e3a8a');
      rowRange.setFontWeight('bold');
      sheet.setRowHeight(r, 24);
      dataRowCounter = 0;
    } else if (st.type === 'row') {
      mergeTrailingEmptyCells_(sheet, r, rows[r - 1]);
      rowRange.setBackground(dataRowCounter % 2 === 0 ? '#ffffff' : '#f8fafc');
      sheet.getRange(r, 1, 1, 1).setFontWeight('bold');
      rowRange.setBorder(null, null, true, null, null, null, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
      dataRowCounter++;
    } else if (st.type === 'tip') {
      rowRange.merge();
      rowRange.setBackground('#fef9c3');
      rowRange.setFontColor('#713f12');
      rowRange.setFontWeight('bold');
      rowRange.setBorder(true, true, true, true, false, false, '#facc15', SpreadsheetApp.BorderStyle.SOLID);
    } else if (st.type === 'spacer') {
      sheet.setRowHeight(r, 12);
    }
  }

  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Führt leere Spalten rechts in einer Zeile mit der letzten gefüllten Zelle zusammen,
 * damit schmale 2- oder 3-Spalten-Tabellen in der Legende die volle Breite sauber nutzen.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowIndex 1-basiert
 * @param {Array<string>} rowValues
 */
function mergeTrailingEmptyCells_(sheet, rowIndex, rowValues) {
  var lastNonEmpty = -1;
  for (var i = rowValues.length - 1; i >= 0; i--) {
    if (String(rowValues[i] || '').trim() !== '') {
      lastNonEmpty = i;
      break;
    }
  }
  if (lastNonEmpty >= 0 && lastNonEmpty < rowValues.length - 1) {
    sheet.getRange(rowIndex, lastNonEmpty + 1, 1, rowValues.length - lastNonEmpty).merge();
  }
}

/**
 * Erstellt/ergänzt den Tab „Einstellungen“ (bestehende Benutzerwerte bleiben erhalten).
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function setupSettingsSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.SETTINGS, Math.min(2, ss.getSheets().length));
  }

  var headerRange = sheet.getRange(1, 1, 1, 3);
  headerRange.setValues([['Einstellung', 'Wert', 'Erklärung']]);
  headerRange.setBackground('#1e3a8a');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);

  var defaults = [
    [
      SETTING_KEYS.DEFAULT_MIN_AGE_HOURS,
      DEFAULT_SETTINGS.defaultMinAgeHours,
      'Standard-Mindestalter in Stunden (72 = 3 Tage). Neuere Mails bleiben im Posteingang, sofern eine Regel nichts anderes angibt.'
    ],
    [
      SETTING_KEYS.DAILY_HOUR,
      DEFAULT_SETTINGS.dailyHour,
      'Stunde für den täglichen automatischen Lauf (0 bis 23, z. B. 3 = zwischen 03:00 und 04:00 Uhr). Nach Änderung im Menü „5. Täglichen Trigger einrichten“ klicken.'
    ],
    [
      SETTING_KEYS.SKIP_STARRED,
      DEFAULT_SETTINGS.skipStarred,
      'TRUE = Mails mit Stern werden niemals verschoben oder gelöscht (empfohlen).'
    ],
    [
      SETTING_KEYS.MAX_THREADS_PER_RUN,
      DEFAULT_SETTINGS.maxThreadsPerRun,
      'Sicherheitslimit: Wie viele passende Threads maximal pro Lauf bearbeitet werden. Rest folgt beim nächsten Lauf.'
    ],
    [
      SETTING_KEYS.MAX_LOG_ROWS,
      DEFAULT_SETTINGS.maxLogRows,
      'Wie viele Einträge maximal im Tab „Log“ aufbewahrt werden (ältere werden automatisch entfernt).'
    ],
    [
      SETTING_KEYS.SEND_ERROR_EMAIL,
      DEFAULT_SETTINGS.sendErrorEmail,
      'TRUE = Du bekommst eine kurze E-Mail an dich selbst, falls z. B. ein Label nicht existiert oder eine Regel fehlerhaft ist.'
    ],
    [
      SETTING_KEYS.USE_TURBO_SEARCH,
      DEFAULT_SETTINGS.useTurboSearch,
      'TRUE = Nutzt den schnellen Gmail-Suchindex gezielt für deine Regeln (extrem schnell bei großen Posteingängen, empfohlen!). FALSE = Prüft jede einzelne Mail im Posteingang.'
    ]
  ];

  // Vorhandene Keys merken, damit Benutzer-Einstellungen erhalten bleiben
  var existingKeys = {};
  if (sheet.getLastRow() > 1) {
    var existingData = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < existingData.length; i++) {
      var k = String(existingData[i][0] || '').trim();
      if (k) {
        existingKeys[k] = i + 2;
      }
    }
  }

  for (var d = 0; d < defaults.length; d++) {
    var key = defaults[d][0];
    if (!existingKeys[key]) {
      var targetRow = Math.max(2, sheet.getLastRow() + 1);
      sheet.getRange(targetRow, 1, 1, 3).setValues([defaults[d]]);
      if (typeof defaults[d][1] === 'boolean') {
        sheet.getRange(targetRow, 2, 1, 1).insertCheckboxes();
      }
    }
  }

  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 110);
  sheet.setColumnWidth(3, 520);
  if (sheet.getLastRow() > 1) {
    var bodyRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3);
    bodyRange.setWrap(true);
    bodyRange.setVerticalAlignment('middle');
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).setFontWeight('bold');
    sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).setHorizontalAlignment('center');
  }

  return sheet;
}

/**
 * Erstellt/formatiert den Tab „Log“ (bestehende Einträge bleiben erhalten).
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function setupLogSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.LOG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.LOG, Math.min(3, ss.getSheets().length));
  }

  var headerRange = sheet.getRange(1, 1, 1, LOG_HEADERS.length);
  headerRange.setValues([LOG_HEADERS]);
  headerRange.setBackground('#1e3a8a');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);

  var widths = [145, 85, 135, 85, 165, 220, 260, 75, 95, 290];
  for (var c = 0; c < widths.length; c++) {
    sheet.setColumnWidth(c + 1, widths[c]);
  }

  return sheet;
}

/**
 * Entfernt das leere Standard-Blatt („Tabellenblatt1“ / „Sheet1“), wenn es ungenutzt ist.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function removeUnusedDefaultSheet_(ss) {
  var candidates = ['Tabellenblatt1', 'Sheet1'];
  for (var i = 0; i < candidates.length; i++) {
    var defaultSheet = ss.getSheetByName(candidates[i]);
    if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0 && defaultSheet.getLastColumn() === 0) {
      ss.deleteSheet(defaultSheet);
    }
  }
}
