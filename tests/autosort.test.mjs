import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CODE_PATH = path.resolve(__dirname, '..', 'Code.gs');
const CODE_SOURCE = fs.readFileSync(CODE_PATH, 'utf8');

/**
 * Lädt Code.gs in einen isolierten V8-Kontext (analog zu Google Apps Script).
 */
function loadGasContext(mocks = {}) {
  const context = {
    console,
    Date,
    Math,
    Number,
    String,
    Boolean,
    Array,
    Object,
    RegExp,
    Error,
    isFinite,
    Logger: { log: () => {} },
    ...mocks
  };
  vm.createContext(context);
  vm.runInContext(CODE_SOURCE, context, { filename: 'Code.gs' });
  return context;
}

// ----------------------------------------------------------------------------
// 1. EINSTELLUNGEN
// ----------------------------------------------------------------------------

test('parseSettingsMap nutzt Standardwerte und parst gültige benutzerdefinierte Werte', () => {
  const gas = loadGasContext();

  const defaults = gas.parseSettingsMap([]);
  assert.equal(defaults.defaultMinAgeHours, 72);
  assert.equal(defaults.dailyHour, 3);
  assert.equal(defaults.skipStarred, true);
  assert.equal(defaults.maxThreadsPerRun, 200);
  assert.equal(defaults.maxLogRows, 1000);
  assert.equal(defaults.sendErrorEmail, true);
  assert.equal(defaults.useTurboSearch, true);

  const custom = gas.parseSettingsMap([
    ['Einstellung', 'Wert', 'Erklärung'],
    ['Standard-Mindestalter (Stunden)', '48,5', ''],
    ['Tägliche Uhrzeit (Stunde 0-23)', 6, ''],
    ['Mails mit Stern überspringen', 'NEIN', ''],
    ['Max. Threads pro Durchlauf', 50, ''],
    ['Max. Log-Zeilen', 250, ''],
    ['Warn-E-Mail bei Fehlern senden', false, '']
  ]);

  assert.equal(custom.defaultMinAgeHours, 48.5);
  assert.equal(custom.dailyHour, 6);
  assert.equal(custom.skipStarred, false);
  assert.equal(custom.maxThreadsPerRun, 50);
  assert.equal(custom.maxLogRows, 250);
  assert.equal(custom.sendErrorEmail, false);
});

test('parseSettingsMap ignoriert ungültige Werte und fällt sicher auf Defaults zurück', () => {
  const gas = loadGasContext();
  const parsed = gas.parseSettingsMap([
    ['Einstellung', 'Wert'],
    ['Standard-Mindestalter (Stunden)', -10],
    ['Tägliche Uhrzeit (Stunde 0-23)', 25],
    ['Max. Threads pro Durchlauf', 0],
    ['Max. Log-Zeilen', 2]
  ]);

  assert.equal(parsed.defaultMinAgeHours, 72);
  assert.equal(parsed.dailyHour, 3);
  assert.equal(parsed.maxThreadsPerRun, 200);
  assert.equal(parsed.maxLogRows, 1000);
});

// ----------------------------------------------------------------------------
// 2. SUCHSYNTAX (|, !, /regex/)
// ----------------------------------------------------------------------------

test('parseFieldExpression + evaluateFieldMatcher: Substring, ODER (|), Ausschluss (!)', () => {
  const gas = loadGasContext();

  const simple = gas.parseFieldExpression('amazon', 'Absender');
  assert.equal(simple.error, null);
  assert.equal(gas.evaluateFieldMatcher(simple, 'Auto-Confirm <auto@AMAZON.de>'), true);
  assert.equal(gas.evaluateFieldMatcher(simple, 'info@ebay.de'), false);

  const withOrAndNeg = gas.parseFieldExpression('amazon | amzn | !werbung | !angebote', 'Betreff');
  assert.equal(withOrAndNeg.error, null);
  assert.equal(gas.evaluateFieldMatcher(withOrAndNeg, 'Ihre Amazon Bestellung'), true);
  assert.equal(gas.evaluateFieldMatcher(withOrAndNeg, 'Versand von amzn.to'), true);
  assert.equal(gas.evaluateFieldMatcher(withOrAndNeg, 'Amazon Werbung für Sie'), false);
  assert.equal(gas.evaluateFieldMatcher(withOrAndNeg, 'AMZN Angebote der Woche'), false);
  assert.equal(gas.evaluateFieldMatcher(withOrAndNeg, 'Normale Mail'), false);

  // Nur Ausschluss-Kriterium
  const onlyNeg = gas.parseFieldExpression('!werbung | !newsletter', 'Betreff');
  assert.equal(onlyNeg.error, null);
  assert.equal(gas.evaluateFieldMatcher(onlyNeg, 'Wichtige Vertragsinfo'), true);
  assert.equal(gas.evaluateFieldMatcher(onlyNeg, 'Unser Newsletter im Dezember'), false);

  // Ausrufezeichen mitten im normalen Text darf KEIN Ausschluss sein
  const exclamationInside = gas.parseFieldExpression('Achtung! Wichtig', 'Betreff');
  assert.equal(exclamationInside.error, null);
  assert.equal(gas.evaluateFieldMatcher(exclamationInside, 'Achtung! Wichtig: Bitte prüfen'), true);
  assert.equal(gas.evaluateFieldMatcher(exclamationInside, 'Normale Nachricht'), false);
});

test('parseFieldExpression: Regex mit internem Pipe (|), escaped Slash und Negation', () => {
  const gas = loadGasContext();

  // Pipe innerhalb /rechnung|quittung/ darf NICHT zerschnitten werden!
  const combo = gas.parseFieldExpression('/rechnung|quittung/ | beleg | !/storno|entwurf/', 'Betreff');
  assert.equal(combo.error, null);
  assert.equal(gas.evaluateFieldMatcher(combo, 'Ihre RECHNUNG Nr. 123'), true);
  assert.equal(gas.evaluateFieldMatcher(combo, 'Quittung für Einkauf'), true);
  assert.equal(gas.evaluateFieldMatcher(combo, 'Zahlungsbeleg'), true);
  assert.equal(gas.evaluateFieldMatcher(combo, 'Rechnung Storno #123'), false);
  assert.equal(gas.evaluateFieldMatcher(combo, 'Beleg Entwurf'), false);

  // Escaped Slash im Regex
  const slashRegex = gas.parseFieldExpression('/bestellung\\/2026/ | fallback', 'Betreff');
  assert.equal(slashRegex.error, null);
  assert.equal(gas.evaluateFieldMatcher(slashRegex, 'Bestellung/2026 abgeschlossen'), true);
  assert.equal(gas.evaluateFieldMatcher(slashRegex, 'Fallback-Mail'), true);

  // URL-Pfad ohne schließenden Slash bleibt normaler Teilstring
  const urlPath = gas.parseFieldExpression('/orders/details', 'Text');
  assert.equal(urlPath.error, null);
  assert.equal(gas.evaluateFieldMatcher(urlPath, 'https://shop.de/orders/details?id=1'), true);

  // Ungültiger Regex liefert klare Fehlermeldung
  const badRegex = gas.parseFieldExpression('/[kaputt/', 'Betreff');
  assert.ok(badRegex.error);
  assert.match(badRegex.error, /Ungültiger regulärer Ausdruck/);

  // Leeres „!“ liefert Fehlermeldung
  const emptyNeg = gas.parseFieldExpression('amazon | !', 'Absender');
  assert.ok(emptyNeg.error);
});

// ----------------------------------------------------------------------------
// 3. REGEL-PARSING & VALIDIERUNG
// ----------------------------------------------------------------------------

test('parseRules validiert Labels (case-insensitive), Fehlerzeilen und Blockierung fehlender Labels', () => {
  const gas = loadGasContext();

  const rows = [
    gas.RULE_HEADERS,
    // Zeile 2: Inaktiv -> ignorieren
    [false, 'amazon', '', '', '', '', 'Verschieben', 'NichtDa', 0, '', ''],
    // Zeile 3: Aktiv, aber kein Suchkriterium -> Warnung & übersprungen
    [true, '', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', ''],
    // Zeile 4: Gültig, Groß-/Kleinschreibung am Label abweichend -> auf existierendes Label normalisiert
    [true, 'amazon', 'rechnung', '', '', '12,5', 'Verschieben', 'finanzen/rechnungen', 4, '', ''],
    // Zeile 5: Existierendes Label fehlt in Gmail -> Warnung, aber als Blocker in Liste!
    [true, 'amazon', 'gutschein', '', '', '', 'Verschieben', 'TippfehlerLabel', 0, '', ''],
    // Zeile 6: Löschen braucht kein Label
    [true, 'spam@example.com', '', '', '', 0, 'Löschen', '', 2, '', ''],
    // Zeile 7: Ungültige Aktion -> Warnung & übersprungen
    [true, 'test', '', '', '', '', 'Weiterleiten', 'Shopping/Amazon', 0, '', ''],
    // Zeile 8: Ungültiges Min. Alter -> Warnung & übersprungen
    [true, 'test', '', '', '', 'abc', 'Löschen', '', 0, '', '']
  ];

  const existingLabels = ['Shopping/Amazon', 'Finanzen/Rechnungen'];
  const result = gas.parseRules(rows, existingLabels, 72);

  assert.equal(result.rules.length, 3);
  assert.equal(result.warnings.length, 4);

  // Zeile 4
  assert.equal(result.rules[0].rowNumber, 4);
  assert.equal(result.rules[0].targetLabel, 'Finanzen/Rechnungen');
  assert.equal(result.rules[0].minAgeHours, 12.5);
  assert.equal(result.rules[0].targetLabelMissing, false);

  // Zeile 5 (Blocker!)
  assert.equal(result.rules[1].rowNumber, 5);
  assert.equal(result.rules[1].targetLabelMissing, true);
  assert.equal(result.rules[1].requestedLabel, 'TippfehlerLabel');

  // Zeile 6 (Löschen mit 0h Alter)
  assert.equal(result.rules[2].rowNumber, 6);
  assert.equal(result.rules[2].action, 'Löschen');
  assert.equal(result.rules[2].minAgeHours, 0);
});

// ----------------------------------------------------------------------------
// 4. THREAD-AUSWAHL, PRIORITÄT, 72H-ALTER & LAZY BODY
// ----------------------------------------------------------------------------

test('selectLatestIncomingMessage ignoriert eigene Antworten, Aliase, Entwürfe und Papierkorb', () => {
  const gas = loadGasContext();
  const own = ['ich@gmail.com', 'alias@meinedomain.de'];

  const messages = [
    { from: 'Amazon <order@amazon.de>', subject: 'Bestellung', isDraft: false, isInTrash: false },
    { from: 'Ich <ich@gmail.com>', subject: 'Re: Bestellung', isDraft: false, isInTrash: false },
    { from: 'Support <hilfe@amazon.de>', subject: 'Re: Bestellung', isDraft: false, isInTrash: false },
    { from: 'Alias <alias@meinedomain.de>', subject: 'Re: Bestellung', isDraft: false, isInTrash: false },
    { from: 'Support <hilfe@amazon.de>', subject: 'Entwurf', isDraft: true, isInTrash: false },
    { from: 'Gelöscht <trash@amazon.de>', subject: 'Weg', isDraft: false, isInTrash: true }
  ];

  const latest = gas.selectLatestIncomingMessage(messages, own);
  assert.equal(latest.from, 'Support <hilfe@amazon.de>');
  assert.equal(latest.subject, 'Re: Bestellung');

  // Reine Notiz an sich selbst -> null
  const selfOnly = [
    { from: 'ich@gmail.com', subject: 'Notiz', isDraft: false, isInTrash: false }
  ];
  assert.equal(gas.selectLatestIncomingMessage(selfOnly, own), null);
});

test('evaluateThreadAgainstRules: Strikt Top-Down, kein Durchfallen bei zu junger oder blockierter oberer Regel', () => {
  const gas = loadGasContext();
  const nowMs = Date.UTC(2026, 11, 26, 12, 0, 0);
  const hoursAgo = (h) => nowMs - h * 3600000;

  const { rules } = gas.parseRules(
    [
      gas.RULE_HEADERS,
      // Regel 1 (Zeile 2): Speziell, 168h Alter
      [true, 'amazon', 'rechnung', '', '', 168, 'Verschieben', 'Finanzen/Rechnungen', 0, '', ''],
      // Regel 2 (Zeile 3): Speziell, Tippfehler-Label (blockiert!)
      [true, 'amazon', 'retoure', '', '', '', 'Verschieben', 'GibtsNicht', 0, '', ''],
      // Regel 3 (Zeile 4): Allgemein, 72h Standard
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', '']
    ],
    ['Finanzen/Rechnungen', 'Shopping/Amazon'],
    72
  );

  // Fall A: Amazon-Rechnung ist 80h alt -> passt zu Regel 1 (168h), darf NICHT in Regel 3 (72h) durchfallen!
  const invoice80h = {
    id: 't1',
    lastMessageDateMs: hoursAgo(80),
    messages: [{ from: 'auto@amazon.de', subject: 'Ihre Rechnung #1', to: 'ich@gmail.com', cc: '', isDraft: false, isInTrash: false }]
  };
  const resA = gas.evaluateThreadAgainstRules(invoice80h, rules, nowMs, ['ich@gmail.com']);
  assert.equal(resA.decision, 'TOO_YOUNG');
  assert.equal(resA.rule.rowNumber, 2);

  // Fall B: Amazon-Rechnung ist 168h alt -> Regel 1 greift!
  const invoice168h = { ...invoice80h, lastMessageDateMs: hoursAgo(168) };
  const resB = gas.evaluateThreadAgainstRules(invoice168h, rules, nowMs, ['ich@gmail.com']);
  assert.equal(resB.decision, 'APPLY');
  assert.equal(resB.rule.rowNumber, 2);
  assert.equal(resB.rule.targetLabel, 'Finanzen/Rechnungen');

  // Fall C: Amazon-Retoure (100h alt) -> Regel 2 hat fehlendes Label, darf NICHT in Regel 3 durchfallen!
  const retoure = {
    id: 't2',
    lastMessageDateMs: hoursAgo(100),
    messages: [{ from: 'auto@amazon.de', subject: 'Ihre Retoure', to: 'ich@gmail.com', cc: '', isDraft: false, isInTrash: false }]
  };
  const resC = gas.evaluateThreadAgainstRules(retoure, rules, nowMs, ['ich@gmail.com']);
  assert.equal(resC.decision, 'BLOCKED_MISSING_LABEL');
  assert.equal(resC.rule.rowNumber, 3);

  // Fall D: Normale Amazon-Mail mit 71,9h -> TOO_YOUNG; mit 72,0h -> APPLY Regel 3
  const order71 = {
    id: 't3',
    lastMessageDateMs: hoursAgo(71.9),
    messages: [{ from: 'auto@amazon.de', subject: 'Versandt', to: 'ich@gmail.com', cc: '', isDraft: false, isInTrash: false }]
  };
  assert.equal(gas.evaluateThreadAgainstRules(order71, rules, nowMs, ['ich@gmail.com']).decision, 'TOO_YOUNG');

  const order72 = { ...order71, lastMessageDateMs: hoursAgo(72) };
  const resD = gas.evaluateThreadAgainstRules(order72, rules, nowMs, ['ich@gmail.com']);
  assert.equal(resD.decision, 'APPLY');
  assert.equal(resD.rule.rowNumber, 4);
  assert.equal(resD.rule.targetLabel, 'Shopping/Amazon');
});

test('evaluateThreadAgainstRules lädt getPlainBody() nur lazy und prüft Empfänger inkl. CC', () => {
  const gas = loadGasContext();
  const nowMs = Date.UTC(2026, 11, 26, 12, 0, 0);

  const { rules } = gas.parseRules(
    [
      gas.RULE_HEADERS,
      [true, 'amazon', '', '', 'kundennummer 999', '', 'Verschieben', 'Shopping/Amazon', 0, '', ''],
      [true, '', '', 'ich+verein@gmail.com', '', '', 'Verschieben', 'Verein', 0, '', '']
    ],
    ['Shopping/Amazon', 'Verein'],
    72
  );

  let bodyCalls = 0;
  const nonAmazonWithCc = {
    id: 't-cc',
    lastMessageDateMs: nowMs - 80 * 3600000,
    messages: [
      {
        from: 'vorstand@club.de',
        subject: 'Einladung',
        to: 'alle@club.de',
        cc: 'ich+verein@gmail.com',
        isDraft: false,
        isInTrash: false,
        getPlainBody: () => {
          bodyCalls++;
          return 'irgendwas';
        }
      }
    ]
  };

  const res = gas.evaluateThreadAgainstRules(nonAmazonWithCc, rules, nowMs, ['ich@gmail.com']);
  assert.equal(res.decision, 'APPLY');
  assert.equal(res.rule.targetLabel, 'Verein');
  assert.equal(bodyCalls, 0, 'getPlainBody darf nicht aufgerufen werden, wenn Absender schon nicht passt');
});

test('buildGmailSearchQuery berechnet sicheren older_than-Vorfilter dynamisch', () => {
  const gas = loadGasContext();

  // Standard 72h -> older_than:2d (1 Tag Sicherheits-Puffer)
  assert.equal(
    gas.buildGmailSearchQuery([{ minAgeHours: 72 }], { defaultMinAgeHours: 72, skipStarred: true }),
    'in:inbox -is:starred older_than:2d'
  );

  // Eine Regel mit 24h -> kein older_than-Filter!
  assert.equal(
    gas.buildGmailSearchQuery([{ minAgeHours: 72 }, { minAgeHours: 24 }], { defaultMinAgeHours: 72, skipStarred: true }),
    'in:inbox -is:starred'
  );

  // Alle Regeln >= 168h, Sterne nicht überspringen -> older_than:6d ohne -is:starred
  assert.equal(
    gas.buildGmailSearchQuery([{ minAgeHours: 168 }], { defaultMinAgeHours: 72, skipStarred: false }),
    'in:inbox older_than:6d'
  );
});

test('buildRuleSearchTerms & buildSearchPlans erstellen strikt flache Gmail-Queries (ohne verschachtelte Klammern)', () => {
  const gas = loadGasContext();
  const { rules } = gas.parseRules(
    [
      gas.RULE_HEADERS,
      [true, 'amazon | @amzn.to', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', ''],
      [true, '@paypal.de', 'rechnung', '', '', '', 'Verschieben', 'Finanzen', 0, '', ''],
      [true, 'newsletter@', '', '', '', 24, 'Löschen', '', 0, '', ''],
      [true, 'ebay', '/bestellung\\s+#\\d+/', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', ''],
      [true, '', '', 'ich+verein@gmail.com', '', '', 'Verschieben', 'Verein', 0, '', '']
    ],
    ['Shopping/Amazon', 'Finanzen', 'Verein'],
    72
  );

  // Regel 1: Wort ohne Punkt -> freies Wort „amazon“; Domain mit Punkt -> „from:amzn.to“
  assert.deepEqual(Array.from(gas.buildRuleSearchTerms(rules[0])), ['amazon', 'from:amzn.to']);
  // Regel 2: Beste Spalte (Absender) genügt als flacher Vorfilter
  assert.deepEqual(Array.from(gas.buildRuleSearchTerms(rules[1])), ['from:paypal.de']);
  // Regel 3: Nachgestelltes @ bereinigt -> freies Wort „newsletter“
  assert.deepEqual(Array.from(gas.buildRuleSearchTerms(rules[2])), ['newsletter']);
  // Regel 4: Absender ist Klartext, Betreff ist Regex -> trotzdem über „ebay“ indizierbar!
  assert.deepEqual(Array.from(gas.buildRuleSearchTerms(rules[3])), ['ebay']);
  // Regel 5: Empfänger erzeugt flache to: + cc: Begriffe ohne Klammer-Verschachtelung
  assert.deepEqual(Array.from(gas.buildRuleSearchTerms(rules[4])), ['to:ich+verein@gmail.com', 'cc:ich+verein@gmail.com']);

  const plan = gas.buildSearchPlans(rules, { defaultMinAgeHours: 72, skipStarred: true, useTurboSearch: true });
  assert.equal(plan.needsFullScan, false);
  // 2 getrennte Buckets: 72h (older_than:2d) und 24h (ohne older_than)
  assert.equal(plan.turboQueries.length, 2);
  assert.match(plan.turboQueries[0], /^in:inbox -is:starred older_than:2d /);
  assert.equal(plan.turboQueries[1], 'in:inbox -is:starred newsletter');

  // Keine verschachtelten Klammern in irgendeiner Gmail-Query!
  for (const q of plan.turboQueries) {
    assert.doesNotMatch(q, /\([^()]*\(/, `Query darf keine verschachtelten Klammern enthalten: ${q}`);
  }

  // Reine Regex-/Ausschluss-Regel erzwingt Fallback-Scan zusätzlich zur Turbo-Suche
  const { rules: mixedRules } = gas.parseRules(
    [
      gas.RULE_HEADERS,
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', ''],
      [true, '!wichtig', '', '', '', '', 'Löschen', '', 0, '', '']
    ],
    ['Shopping/Amazon'],
    72
  );
  const mixedPlan = gas.buildSearchPlans(mixedRules, { defaultMinAgeHours: 72, skipStarred: true, useTurboSearch: true });
  assert.equal(mixedPlan.turboQueries.length, 1);
  assert.equal(mixedPlan.needsFullScan, true);
  assert.equal(mixedPlan.fullScanQuery, 'in:inbox -is:starred older_than:2d');
});

// ----------------------------------------------------------------------------
// 5. END-TO-END-ORCHESTRIERUNG MIT MOCK-GOOGLE-APIS
// ----------------------------------------------------------------------------

function createMockGasEnvironment({
  labelNames = [],
  inboxThreads = [],
  rulesRows = [],
  settingsRows = [],
  ownEmail = 'ich@gmail.com',
  aliases = []
}) {
  const sheets = new Map();
  const sentEmails = [];
  const alerts = [];
  const triggers = [];

  function makeSheet(name, initialData = []) {
    const grid = initialData.map((r) => [...r]);
    let maxRows = Math.max(grid.length, 50);
    let maxCols = Math.max(grid.reduce((m, r) => Math.max(m, r.length), 0), 11);

    function ensureSize(rCount, cCount) {
      while (grid.length < rCount) grid.push([]);
      for (let r = 0; r < rCount; r++) {
        while (grid[r].length < cCount) grid[r].push('');
      }
      if (rCount > maxRows) maxRows = rCount;
      if (cCount > maxCols) maxCols = cCount;
    }

    function makeRange(row, col, numRows, numCols) {
      return {
        getValues() {
          const out = [];
          for (let r = 0; r < numRows; r++) {
            const srcRow = grid[row - 1 + r] || [];
            const rowCopy = [];
            for (let c = 0; c < numCols; c++) {
              rowCopy.push(srcRow[col - 1 + c] ?? '');
            }
            out.push(rowCopy);
          }
          return out;
        },
        setValues(vals) {
          ensureSize(row - 1 + numRows, col - 1 + numCols);
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) {
              grid[row - 1 + r][col - 1 + c] = vals[r][c];
            }
          }
          return this;
        },
        setRichTextValues() { return this; },
        setBackground() { return this; },
        setBackgrounds() { return this; },
        setFontColor() { return this; },
        setFontWeight() { return this; },
        setFontSize() { return this; },
        setFontFamily() { return this; },
        setHorizontalAlignment() { return this; },
        setVerticalAlignment() { return this; },
        setWrap() { return this; },
        setNotes() { return this; },
        setNumberFormat() { return this; },
        setBorder() { return this; },
        setDataValidation() { return this; },
        clearDataValidations() { return this; },
        insertCheckboxes() { return this; },
        merge() { return this; },
        breakApart() { return this; }
      };
    }

    return {
      _grid: grid,
      getName: () => name,
      getLastRow: () => grid.length,
      getLastColumn: () => grid.reduce((m, r) => Math.max(m, r.length), 0),
      getMaxRows: () => maxRows,
      getMaxColumns: () => maxCols,
      getDataRange: () => {
        const lr = Math.max(1, grid.length);
        const lc = Math.max(1, grid.reduce((m, r) => Math.max(m, r.length), 0));
        return makeRange(1, 1, lr, lc);
      },
      getRange: (r, c, nr = 1, nc = 1) => makeRange(r, c, nr, nc),
      insertRowsAfter(afterRow, howMany) {
        const blanks = Array.from({ length: howMany }, () => []);
        grid.splice(afterRow, 0, ...blanks);
        maxRows += howMany;
      },
      deleteRows(startRow, howMany) {
        grid.splice(startRow - 1, howMany);
      },
      clear() {
        grid.length = 0;
      },
      setRowHeight() {},
      setColumnWidth() {},
      setFrozenRows() {}
    };
  }

  if (rulesRows.length > 0) sheets.set('Regeln', makeSheet('Regeln', rulesRows));
  if (settingsRows.length > 0) sheets.set('Einstellungen', makeSheet('Einstellungen', settingsRows));

  // Gmail-Zustand
  const liveInbox = [...inboxThreads];
  const labelObjects = new Map();
  for (const lName of labelNames) {
    labelObjects.set(lName, {
      getName: () => lName,
      addToThread(thread) {
        thread._raw._actions.push(`LABEL:${lName}`);
        thread._raw._labels.push(lName);
      }
    });
  }

  function wrapThread(t) {
    t._actions = t._actions || [];
    t._labels = t._labels || [];
    t._inInbox = t._inInbox !== false;
    t._inTrash = false;
    return {
      _raw: t,
      getId: () => t.id,
      getLastMessageDate: () => new Date(t.lastMessageDateMs),
      hasStarredMessages: () => Boolean(t.starred),
      getMessages: () =>
        t.messages.map((m) => ({
          getFrom: () => m.from || '',
          getSubject: () => m.subject || '',
          getTo: () => m.to || '',
          getCc: () => m.cc || '',
          isDraft: () => Boolean(m.isDraft),
          isInTrash: () => Boolean(m.isInTrash),
          isStarred: () => Boolean(t.starred),
          getDate: () => new Date(m.dateMs ?? t.lastMessageDateMs),
          getPlainBody: () => m.body || ''
        })),
      moveToArchive() {
        t._actions.push('ARCHIVE');
        t._inInbox = false;
      },
      moveToTrash() {
        t._actions.push('TRASH');
        t._inInbox = false;
        t._inTrash = true;
      }
    };
  }

  const wrappedThreads = liveInbox.map(wrapThread);

  const mockSpreadsheet = {
    getSheetByName: (n) => sheets.get(n) || null,
    getSheets: () => Array.from(sheets.values()),
    insertSheet: (n) => {
      const sh = makeSheet(n, []);
      sheets.set(n, sh);
      return sh;
    },
    deleteSheet: (sh) => sheets.delete(sh.getName()),
    setActiveSheet: () => {},
    getSpreadsheetTimeZone: () => 'Europe/Berlin',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/mock-sheet'
  };

  const mocks = {
    SpreadsheetApp: {
      BorderStyle: { SOLID: 'SOLID' },
      getActiveSpreadsheet: () => mockSpreadsheet,
      getUi: () => ({
        Button: { OK: 'OK', CANCEL: 'CANCEL' },
        ButtonSet: { OK: 'OK', OK_CANCEL: 'OK_CANCEL' },
        alert: (title, msg) => {
          alerts.push({ title, msg });
          return 'OK';
        }
      }),
      newDataValidation: () => {
        const builder = {
          requireCheckbox: () => builder,
          requireValueInList: () => builder,
          setAllowInvalid: () => builder,
          setHelpText: () => builder,
          build: () => ({})
        };
        return builder;
      },
      newRichTextValue: () => {
        const builder = {
          setText: () => builder,
          setLinkUrl: () => builder,
          build: () => ({})
        };
        return builder;
      }
    },
    GmailApp: {
      getUserLabels: () => Array.from(labelObjects.values()),
      getAliases: () => aliases,
      getMessagesForThreads: (threadList) => threadList.map((wt) => wt.getMessages()),
      search: (query, start, max) => {
        const skipStarred = query.includes('-is:starred');
        // Extrahiere alle Turbo-Suchbegriffe hinter Basis-Operatoren (in:inbox, -is:starred, older_than:...)
        const stripped = query
          .replace(/\bin:inbox\b/g, '')
          .replace(/-is:starred\b/g, '')
          .replace(/\bolder_than:\d+d\b/g, '')
          .trim();

        const rawTerms = stripped
          ? stripped
              .replace(/^\(|\)$/g, '')
              .split(/\s+OR\s+/)
              .map((s) => s.trim())
              .filter(Boolean)
          : [];

        const currentInbox = wrappedThreads.filter((wt) => {
          if (!wt._raw._inInbox) return false;
          if (skipStarred && wt._raw.starred) return false;
          if (rawTerms.length > 0) {
            return wt._raw.messages.some((msg) => {
              const fromLower = (msg.from || '').toLowerCase();
              const subjLower = (msg.subject || '').toLowerCase();
              const toLower = ((msg.to || '') + ' ' + (msg.cc || '')).toLowerCase();
              const bodyLower = (msg.body || '').toLowerCase();
              const allLower = `${fromLower} ${subjLower} ${toLower} ${bodyLower}`;

              return rawTerms.some((term) => {
                const clean = (v) => v.replace(/^"|"$/g, '').toLowerCase();
                if (term.startsWith('from:')) return fromLower.includes(clean(term.slice(5)));
                if (term.startsWith('subject:')) return subjLower.includes(clean(term.slice(8)));
                if (term.startsWith('to:') || term.startsWith('cc:')) return toLower.includes(clean(term.slice(3)));
                return allLower.includes(clean(term));
              });
            });
          }
          return true;
        });
        return currentInbox.slice(start, start + max);
      },
      sendEmail: (to, subject, body) => {
        sentEmails.push({ to, subject, body });
      }
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => ownEmail }),
      getEffectiveUser: () => ({ getEmail: () => ownEmail }),
      getScriptTimeZone: () => 'Europe/Berlin'
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {}
      })
    },
    ScriptApp: {
      getProjectTriggers: () => [...triggers],
      deleteTrigger: (tr) => {
        const idx = triggers.indexOf(tr);
        if (idx !== -1) triggers.splice(idx, 1);
      },
      newTrigger: (handler) => ({
        timeBased: () => ({
          everyDays: (days) => ({
            atHour: (hour) => ({
              create: () => {
                const tr = { getHandlerFunction: () => handler, days, hour };
                triggers.push(tr);
                return tr;
              }
            })
          })
        })
      })
    }
  };

  const gas = loadGasContext(mocks);
  return { gas, sheets, wrappedThreads, sentEmails, alerts, triggers };
}

test('End-to-End: setupSheet legt alle 4 Tabs inkl. Legende an und überschreibt bestehende Regeln nicht', () => {
  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon', 'Finanzen/Rechnungen']
  });

  env.gas.setupSheet();

  assert.ok(env.sheets.has('Regeln'));
  assert.ok(env.sheets.has('Anleitung & Legende'));
  assert.ok(env.sheets.has('Einstellungen'));
  assert.ok(env.sheets.has('Log'));

  // Legende enthält verständliche Abschnitte
  const legendText = env.sheets.get('Anleitung & Legende')._grid.flat().join(' ');
  assert.match(legendText, /FÜR DUMMIES/i);
  assert.match(legendText, /72 Stunden/);
  assert.match(legendText, /Dry-Run/);
  assert.match(legendText, /Papierkorb/);

  // Eigene Regel hinzufügen und setupSheet erneut ausführen -> darf NICHT gelöscht werden!
  const rulesSheet = env.sheets.get('Regeln');
  rulesSheet._grid.push([true, 'meinebank', '', '', '', '', 'Verschieben', 'Finanzen/Rechnungen', 0, '', 'Eigene Regel']);
  const countBefore = rulesSheet._grid.length;

  env.gas.setupSheet();
  assert.equal(rulesSheet._grid.length, countBefore);
  assert.equal(rulesSheet._grid[countBefore - 1][1], 'meinebank');
});

test('End-to-End: Dry-Run verändert keine Mails, erhöht keine Treffer und sendet keine Warn-Mail', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon'],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', ''],
      [true, 'spam@bad.de', '', '', '', '', 'Löschen', '', 0, '', ''],
      [true, 'typo@shop.de', '', '', '', '', 'Verschieben', 'GibtsNicht', 0, '', '']
    ],
    inboxThreads: [
      { id: 't1', lastMessageDateMs: h(80), messages: [{ from: 'auto@amazon.de', subject: 'Bestellung' }] },
      { id: 't2', lastMessageDateMs: h(90), messages: [{ from: 'spam@bad.de', subject: 'Angebot' }] }
    ]
  });

  const summary = env.gas.executeAutosort_(true, false);

  assert.equal(summary.movedCount, 1);
  assert.equal(summary.deletedCount, 1);
  assert.equal(summary.warningCount, 1);

  // Keine Mail wurde angerührt!
  assert.deepEqual(env.wrappedThreads[0]._raw._actions, []);
  assert.deepEqual(env.wrappedThreads[1]._raw._actions, []);
  assert.equal(env.wrappedThreads[0]._raw._inInbox, true);
  assert.equal(env.wrappedThreads[1]._raw._inInbox, true);

  // Keine Treffer hochgezählt & keine Warn-Mail im Dry-Run
  assert.equal(env.sheets.get('Regeln')._grid[1][8], 0);
  assert.equal(env.sentEmails.length, 0);

  // Log-Tab hat DRY-RUN-Einträge
  const logGrid = env.sheets.get('Log')._grid;
  assert.ok(logGrid.length >= 4); // Header + 1 Warnung + 2 Test-Aktionen
  assert.equal(logGrid[1][1], 'DRY-RUN');
});

test('End-to-End: Live-Lauf labelt VOR Archivieren, löscht in Papierkorb, schützt Sterne/junge Mails und sendet Warn-Mail', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon'],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 3, '', ''],
      [true, 'newsletter@spam.de', '', '', '', 24, 'Löschen', '', 0, '', ''],
      [true, 'kaputt@shop.de', '', '', '', '', 'Verschieben', 'UnbekanntesLabel', 0, '', '']
    ],
    inboxThreads: [
      // 1) Alt genug (80h), Amazon -> Verschieben
      { id: 't-move', lastMessageDateMs: h(80), messages: [{ from: 'auto@amazon.de', subject: 'Paket' }] },
      // 2) Zu jung (40h), Amazon -> bleibt liegen
      { id: 't-young', lastMessageDateMs: h(40), messages: [{ from: 'auto@amazon.de', subject: 'Neu' }] },
      // 3) Mit Stern (100h), Amazon -> bleibt liegen!
      { id: 't-star', starred: true, lastMessageDateMs: h(100), messages: [{ from: 'auto@amazon.de', subject: 'Wichtig' }] },
      // 4) Newsletter 30h alt (>= 24h Override) -> Papierkorb
      { id: 't-trash', lastMessageDateMs: h(30), messages: [{ from: 'newsletter@spam.de', subject: 'Sale' }] }
    ]
  });

  const summary = env.gas.executeAutosort_(false, false);

  assert.equal(summary.movedCount, 1);
  assert.equal(summary.deletedCount, 1);
  assert.equal(summary.tooYoungCount, 1);
  assert.equal(summary.warningCount, 1);

  // Exakte Reihenfolge: ERST Label, DANN Archivieren!
  assert.deepEqual(env.wrappedThreads[0]._raw._actions, ['LABEL:Shopping/Amazon', 'ARCHIVE']);
  assert.deepEqual(env.wrappedThreads[1]._raw._actions, []);
  assert.deepEqual(env.wrappedThreads[2]._raw._actions, []);
  assert.deepEqual(env.wrappedThreads[3]._raw._actions, ['TRASH']);

  // Trefferzähler aktualisiert (3 -> 4 für Amazon, 0 -> 1 für Newsletter)
  assert.equal(env.sheets.get('Regeln')._grid[1][8], 4);
  assert.ok(env.sheets.get('Regeln')._grid[1][9] instanceof Date);
  assert.equal(env.sheets.get('Regeln')._grid[2][8], 1);

  // Genau 1 gesammelte Warn-Mail wegen „UnbekanntesLabel“
  assert.equal(env.sentEmails.length, 1);
  assert.equal(env.sentEmails[0].to, 'ich@gmail.com');
  assert.match(env.sentEmails[0].body, /UnbekanntesLabel/);
});

test('End-to-End: Pagination überspringt bei Live-Archivierung über mehrere Seiten (120 Threads) keine einzige Mail', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  // 120 Threads im Posteingang: 60 passen (Amazon) + 60 passen nicht (Freund), gemischt über 2 Seiten (> 100)
  const threads = [];
  for (let i = 0; i < 120; i++) {
    const isAmazon = i % 2 === 0;
    threads.push({
      id: `thread-${i}`,
      lastMessageDateMs: h(100),
      messages: [
        {
          from: isAmazon ? `order-${i}@amazon.de` : `freund-${i}@web.de`,
          subject: `Mail #${i}`
        }
      ]
    });
  }

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon'],
    settingsRows: [
      ['Einstellung', 'Wert', 'Erklärung'],
      ['Turbo-Suche (Gmail-Index nutzen)', false, '']
    ],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', '']
    ],
    inboxThreads: threads
  });

  const summary = env.gas.executeAutosort_(false, false);

  assert.equal(summary.searchMode, 'Komplett-Scan');
  assert.equal(summary.movedCount, 60, 'Alle 60 Amazon-Threads über beide Seiten müssen verschoben sein');
  assert.equal(summary.unmatchedCount, 60);
  const remainingAmazon = env.wrappedThreads.filter(
    (wt) => wt._raw._inInbox && wt._raw.messages[0].from.includes('amazon')
  );
  assert.equal(remainingAmazon.length, 0);
});

test('End-to-End: Turbo-Suche verarbeitet auch > 100 Treffer (150 Mails über 2 Seiten) verlustfrei', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  const threads = Array.from({ length: 150 }, (_, i) => ({
    id: `turbo-page-${i}`,
    lastMessageDateMs: h(100),
    messages: [{ from: `order-${i}@amazon.de`, subject: `Bestellung #${i}` }]
  }));

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon'],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', '']
    ],
    inboxThreads: threads
  });

  const summary = env.gas.executeAutosort_(false, false);
  assert.equal(summary.searchMode, 'Turbo-Suche (Gmail-Index)');
  assert.equal(summary.movedCount, 150);
  assert.equal(env.wrappedThreads.filter((wt) => wt._raw._inInbox).length, 0);
});

test('End-to-End: Turbo-Suche findet 5 Treffer ganz hinten in 5.000 Posteingangs-Mails, ohne die 4.995 anderen anzufassen', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  const threads = [];
  for (let i = 0; i < 4995; i++) {
    threads.push({
      id: `noise-${i}`,
      lastMessageDateMs: h(200),
      messages: [{ from: `irgendwer-${i}@example.org`, subject: `Alte Mail #${i}` }]
    });
  }
  for (let j = 0; j < 5; j++) {
    threads.push({
      id: `deep-amazon-${j}`,
      lastMessageDateMs: h(200),
      messages: [{ from: `auto@amazon.de`, subject: `Alte Bestellung #${j}` }]
    });
  }

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon'],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', '']
    ],
    inboxThreads: threads
  });

  const summary = env.gas.executeAutosort_(false, false);

  assert.equal(summary.searchMode, 'Turbo-Suche (Gmail-Index)');
  assert.equal(summary.scannedThreads, 5, 'Darf nur die 5 Treffer aus dem Gmail-Index prüfen, nicht alle 5.000!');
  assert.equal(summary.movedCount, 5);
  assert.equal(summary.stoppedEarlyReason, '');
});

test('End-to-End: Turbo-Suche mit freiem Wort „ebay“ findet Subdomains (@reply1.ebay.de) und lehnt Text-Erwähnungen Dritter ab', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/eBay'],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'ebay', '', '', '', '', 'Verschieben', 'Shopping/eBay', 0, '', '']
    ],
    inboxThreads: [
      { id: 'ebay-sub', lastMessageDateMs: h(336), messages: [{ from: 'Kundenservice <noreply@reply1.ebay.de>', subject: 'Ihr Gebot' }] },
      { id: 'friend-mention', lastMessageDateMs: h(336), messages: [{ from: 'Max <max@web.de>', subject: 'Frage', body: 'Hast du bei ebay geschaut?' }] }
    ]
  });

  const summary = env.gas.executeAutosort_(false, false);

  assert.equal(summary.movedCount, 1);
  assert.equal(summary.unmatchedCount, 1);
  assert.equal(env.wrappedThreads[0]._raw._inInbox, false);
  assert.equal(env.wrappedThreads[1]._raw._inInbox, true);
});

test('End-to-End: installDailyTrigger vermeidet doppelte Trigger und nutzt Uhrzeit aus Einstellungen', () => {
  const env = createMockGasEnvironment({
    settingsRows: [
      ['Einstellung', 'Wert', 'Erklärung'],
      ['Tägliche Uhrzeit (Stunde 0-23)', 5, '']
    ]
  });

  env.gas.installDailyTrigger();
  assert.equal(env.triggers.length, 1);
  assert.equal(env.triggers[0].hour, 5);
  assert.equal(env.triggers[0].getHandlerFunction(), 'runDailyAutosort');

  // Zweiter Aufruf ersetzt statt zu verdoppeln
  env.gas.installDailyTrigger();
  assert.equal(env.triggers.length, 1);

  env.gas.removeDailyTrigger();
  assert.equal(env.triggers.length, 0);
});

test('End-to-End: maxThreadsPerRun begrenzt Aktionen und Log wird auf maxLogRows gekürzt', () => {
  const now = Date.now();
  const h = (hrs) => now - hrs * 3600000;

  const threads = Array.from({ length: 18 }, (_, i) => ({
    id: `cap-${i}`,
    lastMessageDateMs: h(90),
    messages: [{ from: `order-${i}@amazon.de`, subject: `Paket #${i}` }]
  }));

  const env = createMockGasEnvironment({
    labelNames: ['Shopping/Amazon'],
    settingsRows: [
      ['Einstellung', 'Wert', 'Erklärung'],
      ['Max. Threads pro Durchlauf', 12, ''],
      ['Max. Log-Zeilen', 10, '']
    ],
    rulesRows: [
      ['Aktiv', 'Absender', 'Betreff', 'Empfänger', 'Text', 'Min. Alter (h)', 'Aktion', 'Ziel-Label', 'Treffer', 'Zuletzt genutzt', 'Notiz'],
      [true, 'amazon', '', '', '', '', 'Verschieben', 'Shopping/Amazon', 0, '', '']
    ],
    inboxThreads: threads
  });

  const summary = env.gas.executeAutosort_(false, false);

  assert.equal(summary.movedCount, 12);
  assert.match(summary.stoppedEarlyReason, /Maximalanzahl pro Durchlauf \(12 Threads\)/);

  // Log hat Header + max. 10 Datenzeilen (= 11 Zeilen insgesamt)
  const logGrid = env.sheets.get('Log')._grid;
  assert.equal(logGrid.length, 11);
  // 6 Threads warten noch unberührt im Posteingang für den nächsten Lauf
  const remaining = env.wrappedThreads.filter((wt) => wt._raw._inInbox);
  assert.equal(remaining.length, 6);
});

