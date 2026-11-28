/**
 * Familien-Wichteln – Google Apps Script
 * Legt beim Einrichten die Google Tabelle „Wichteln – Daten“ an, speichert dort alles und verschickt die Mails von deinem Google-Konto.
 *
 * Einmalig: Funktion "einrichten" ausführen, dann als Web-App bereitstellen
 * (Ausführen als: Ich · Zugriff: Jeder).
 */

const BLATT_P = 'Personen';
const BLATT_E = 'Einstellungen';
const BLATT_V = 'Verlauf';
const SPALTEN = ['id', 'name', 'email', 'gruppe', 'status', 'wunsch_da', 'eingeladen_am', 'erinnert_am',
  'wunsch_mail_am', 'schluessel', 'wunsch', 'wichtelkind', 'telefon'];

/* ---------- Einmal ausführen ---------- */
function einrichten() {
  const ss = tabelle_(true);
  let p = ss.getSheetByName(BLATT_P);
  if (!p) { p = ss.insertSheet(BLATT_P); p.appendRow(SPALTEN); p.setFrozenRows(1); }
  let e = ss.getSheetByName(BLATT_E);
  if (!e) {
    e = ss.insertSheet(BLATT_E);
    e.getRange(1, 1, 9, 2).setNumberFormat('@').setValues([
      ['titel', 'Familien-Wichteln'], ['budget', '30 €'], ['datum', new Date().getFullYear() + '-12-24'], ['ort', ''],
      ['text', 'Heuer wichteln wir wieder! Schreib deinen Wunschzettel, dann wird ausgelost.'],
      ['phase', 'offen'], ['ausgelost_am', ''], ['sperren', '[]'], ['seite', '']]);
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('GEHEIM')) props.setProperty('GEHEIM', schluessel_() + schluessel_());
  const cfg = einstellungen_();
  if (!cfg.admin_schluessel) setze_('admin_schluessel', 'A' + schluessel_());
  // Löst einmal die Frage nach der Mail-Berechtigung aus:
  MailApp.getRemainingDailyQuota();
  // Jeden Monatsersten um 9 Uhr nachsehen, ob November ist, und dann an das Wichteln erinnern:
  const gibtEs = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'saisonErinnerung'; });
  if (!gibtEs) ScriptApp.newTrigger('saisonErinnerung').timeBased().onMonthDay(1).atHour(9).create();
  Logger.log('Tabelle: ' + ss.getUrl());
  Logger.log('Fertig. Dein Verwaltungs-Schlüssel steht im Blatt "Einstellungen" in der Zeile admin_schluessel.');
}

/* ---------- Saison ---------- */
function jahr_() { return Number(Utilities.formatDate(new Date(), 'Europe/Vienna', 'yyyy')); }
function monat_() { return Number(Utilities.formatDate(new Date(), 'Europe/Vienna', 'M')); }

// Läuft automatisch am 1. jedes Monats, schickt aber nur im November eine Mail.
function saisonErinnerung() {
  if (monat_() !== 11) return;
  const cfg = einstellungen_();
  if (!cfg.seite) return;
  mail_(cfg, { name: 'du', email: Session.getEffectiveUser().getEmail(), schluessel: cfg.admin_schluessel },
    'Es ist wieder Wichtel-Zeit', 'Zeit fürs Wichteln',
    ['Der November ist da und die Wichtel-Seite ist wieder offen.',
      'Klick in der Verwaltung auf „Neue Runde beginnen“, prüf Namen, Paare und den Tag der Bescherung und schick dann die Einladungen los.'], 'Zur Verwaltung');
}

/* ---------- Web-App ---------- */
function doGet() {
  return ContentService.createTextOutput('Der Wichtel-Dienst läuft.');
}

function doPost(e) {
  let aus;
  const sperre = LockService.getScriptLock();
  try {
    sperre.waitLock(20000);
    aus = bearbeite_(JSON.parse(e.postData.contents));
  } catch (err) {
    aus = { ok: false, error: String(err && err.message ? err.message : err) };
  } finally {
    try { sperre.releaseLock(); } catch (x) {}
  }
  return ContentService.createTextOutput(JSON.stringify(aus)).setMimeType(ContentService.MimeType.JSON);
}

function bearbeite_(req) {
  const cfg = einstellungen_();
  const leute = personen_();
  const k = String(req.k || '');
  if (!k) throw new Error('Öffne bitte den persönlichen Link aus deiner Einladungs-Mail.');

  if (cfg.admin_schluessel && k === cfg.admin_schluessel) {
    if (req.siteUrl && /^https:\/\//.test(req.siteUrl) && req.siteUrl !== cfg.seite) { setze_('seite', req.siteUrl); cfg.seite = req.siteUrl; }
    return verwaltung_(req, cfg, leute);
  }
  const ich = leute.filter(function (p) { return p.schluessel === k; })[0];
  if (!ich) throw new Error('Dieser Link ist nicht mehr gültig. Bitte frag nach einer neuen Einladung.');
  return teilnehmer_(req, cfg, leute, ich);
}

/* ---------- Teilnehmer ---------- */
function teilnehmer_(req, cfg, leute, ich) {
  if (monat_() < 11) throw new Error('Die Wichtel machen Pause. Ab 1. November geht es wieder los.');
  let msg = '';
  if (req.action === 'saveWish') {
    if (req.status) {
      if (cfg.phase === 'ausgelost') throw new Error('Die Auslosung ist schon gelaufen. Zu- oder Absagen geht nicht mehr.');
      if (req.status !== 'ja' && req.status !== 'nein') throw new Error('Unbekannte Antwort.');
      ich.status = req.status;
    }
    if (req.wish) {
      const w = req.wish;
      const sauber = {
        items: (w.items || []).slice(0, 6).map(function (i) { return { t: kurz_(i.t, 200), u: kurz_(i.u, 500) }; }).filter(function (i) { return i.t; }),
        no: kurz_(w.no, 300), note: kurz_(w.note, 500)
      };
      if (!sauber.items.length) throw new Error('Schreib bitte mindestens einen Wunsch auf.');
      ich.wunsch = verschluesseln_(JSON.stringify(sauber), 'wunsch');
      ich.wunsch_da = 'ja';
      if (cfg.phase === 'ausgelost') wichtelBenachrichtigen_(cfg, leute, ich);
    }
    speicherePersonen_(leute);
  }
  const dabei = leute.filter(function (p) { return p.status === 'ja'; });
  let ziel = null;
  if (cfg.phase === 'ausgelost' && ich.wichtelkind) {
    const zid = entschluesseln_(ich.wichtelkind, 'ziel:' + ich.schluessel);
    const z = leute.filter(function (p) { return p.id === zid; })[0];
    if (z) ziel = { name: z.name, wish: wunschVon_(z) };
  }
  return {
    ok: true, msg: msg,
    state: {
      role: 'person', phase: cfg.phase, config: oeffentlich_(cfg),
      me: { name: ich.name, status: ich.status, wish: wunschVon_(ich) },
      progress: { total: leute.length, ja: dabei.length, nein: leute.filter(function (p) { return p.status === 'nein'; }).length,
        wishes: leute.filter(function (p) { return p.wunsch_da === 'ja' && p.status !== 'nein'; }).length },
      target: ziel
    }
  };
}

function wichtelBenachrichtigen_(cfg, leute, ich) {
  const jetzt = Date.now();
  if (ich.wunsch_mail_am && jetzt - Number(ich.wunsch_mail_am) < 60 * 60 * 1000) return; // höchstens eine Mail pro Stunde
  for (let i = 0; i < leute.length; i++) {
    const g = leute[i];
    if (!g.wichtelkind) continue;
    if (entschluesseln_(g.wichtelkind, 'ziel:' + g.schluessel) === ich.id) {
      mail_(cfg, g, 'Neuer Wunschzettel von ' + ich.name, 'Der Wunschzettel hat sich geändert',
        [ich.name + ' hat den Wunschzettel überarbeitet. Schau gleich nach, bevor du einkaufst.'], 'Wunschzettel ansehen');
      ich.wunsch_mail_am = String(jetzt);
      return;
    }
  }
}

/* ---------- Verwaltung ---------- */
function verwaltung_(req, cfg, leute) {
  let msg = '', art = '';
  const a = req.action;
  const los = cfg.phase === 'ausgelost';

  if (a === 'saveSetup') {
    if (los) throw new Error('Nach der Auslosung lässt sich die Runde nicht mehr ändern.');
    const c = req.config || {};
    const neueWerte = { titel: kurz_(c.title, 80), budget: kurz_(c.budget, 30), datum: kurz_(c.date, 10), ort: kurz_(c.place, 80), text: kurz_(c.text, 600) };
    const neu = [];
    (req.people || []).forEach(function (p) {
      const name = kurz_(p.name, 60), email = kurz_(p.email, 120).toLowerCase();
      if (!name || !/^\S+@\S+\.\S+$/.test(email)) throw new Error('Bitte bei jeder Person Name und gültige E-Mail eintragen.');
      const alt = leute.filter(function (x) { return p.id && x.id === p.id; })[0];
      if (alt) { alt.name = name; alt.email = email; alt.gruppe = kurz_(p.group, 40); alt.telefon = kurz_(p.phone, 30); neu.push(alt); }
      else neu.push({ id: 'p' + schluessel_().slice(0, 8), name: name, email: email, gruppe: kurz_(p.group, 40), status: '', wunsch_da: '',
        eingeladen_am: '', erinnert_am: '', wunsch_mail_am: '', schluessel: schluessel_(), wunsch: '', wichtelkind: '', telefon: kurz_(p.phone, 30) });
    });
    const ids = neu.map(function (p) { return p.id; });
    const sperren = (req.blocks || []).filter(function (b) { return b.length === 2 && b[0] !== b[1] && ids.indexOf(b[0]) >= 0 && ids.indexOf(b[1]) >= 0; });
    neueWerte.sperren = JSON.stringify(sperren);
    setze_(neueWerte);
    speicherePersonen_(neu);
    leute = neu; cfg = einstellungen_(); msg = 'Gespeichert.';
  }

  if (a === 'testmail') {
    braucheSeite_(cfg);
    const an = Session.getEffectiveUser().getEmail();
    mail_(cfg, { name: 'du', email: an, schluessel: cfg.admin_schluessel }, 'Test: ' + cfg.titel, 'Die Test-Mail ist da',
      ['So sehen die Mails aus, die deine Familie bekommt. Der Knopf führt bei dieser Test-Mail in die Verwaltung.'], 'Zur Verwaltung');
    msg = 'Test-Mail ist unterwegs an ' + an + '.';
  }

  if (a === 'invite') {
    braucheSeite_(cfg);
    if (los) throw new Error('Die Auslosung ist schon gelaufen.');
    let n = 0;
    leute.forEach(function (p) {
      if (req.id ? p.id !== req.id : p.eingeladen_am) return;
      mail_(cfg, p, 'Einladung: ' + cfg.titel, 'Du bist eingeladen!',
        [cfg.text, zeile_(cfg), 'Über den Knopf sagst du zu und schreibst deinen Wunschzettel. Der Link gehört nur dir, bitte nicht weiterleiten.'], 'Zu meiner Einladung');
      p.eingeladen_am = heute_(); n++;
    });
    speicherePersonen_(leute);
    msg = n ? n + ' Einladung(en) verschickt.' : 'Alle haben ihre Einladung schon bekommen.';
  }

  if (a === 'remind') {
    braucheSeite_(cfg);
    if (los) throw new Error('Die Auslosung ist schon gelaufen.');
    let n = 0;
    leute.forEach(function (p) {
      if (!p.eingeladen_am || p.status === 'nein' || (p.status === 'ja' && p.wunsch_da === 'ja')) return;
      mail_(cfg, p, 'Erinnerung: ' + cfg.titel, p.status === 'ja' ? 'Dein Wunschzettel fehlt noch' : 'Bist du dabei?',
        [p.status === 'ja' ? 'Das Christkind wartet noch auf deinen Wunschzettel. Erst wenn alle da sind, wird ausgelost.'
          : 'Wir warten noch auf deine Antwort. Sag kurz zu oder ab, damit wir auslosen können.', zeile_(cfg)], 'Jetzt erledigen');
      p.erinnert_am = heute_(); n++;
    });
    speicherePersonen_(leute);
    msg = n ? n + ' Erinnerung(en) verschickt.' : 'Niemand muss erinnert werden.';
  }

  if (a === 'check' || a === 'draw') {
    if (los) throw new Error('Es ist schon ausgelost.');
    const dabei = leute.filter(function (p) { return p.status === 'ja'; });
    const offen = leute.filter(function (p) { return !p.status; });
    if (a === 'draw' && offen.length) throw new Error(offen.map(function (p) { return p.name; }).join(', ') + ' haben noch nicht geantwortet. Erinnere sie oder trag sie aus.');
    if (dabei.length < 3) throw new Error('Für eine Auslosung braucht es mindestens 3 Zusagen.');
    const verboten = verbotenAus_(dabei, JSON.parse(cfg.sperren || '[]'));
    const ids = dabei.map(function (p) { return p.id; });
    // Wenn möglich zieht niemand dieselbe Person wie im Vorjahr.
    const strenger = Object.assign({}, verboten);
    const vorjahr = verlauf_(cfg, leute).filter(function (y) { return y.year === jahr_() - 1; })[0];
    if (vorjahr) vorjahr.pairs.forEach(function (p) { strenger[p.gid + '>' + p.rid] = 1; });
    const paare = drawPairs(ids, strenger, true) || drawPairs(ids, strenger, false) || drawPairs(ids, verboten, true) || drawPairs(ids, verboten, false);
    if (!paare) throw new Error('Mit diesen Sperren geht die Auslosung nicht auf. Nimm eine Sperre heraus.');
    if (a === 'check') {
      const ohne = dabei.filter(function (p) { return p.wunsch_da !== 'ja'; });
      msg = 'Die Auslosung geht auf: ' + dabei.length + ' Personen sind dabei.'
        + (offen.length ? ' Antwort fehlt noch von: ' + offen.map(function (p) { return p.name; }).join(', ') + '.' : '')
        + (ohne.length ? ' Wunschzettel fehlt noch von: ' + ohne.map(function (p) { return p.name; }).join(', ') + '.' : '');
    } else {
      braucheSeite_(cfg);
      leute.forEach(function (p) { p.wichtelkind = paare[p.id] ? verschluesseln_(paare[p.id], 'ziel:' + p.schluessel) : ''; });
      speicherePersonen_(leute);
      setze_({ phase: 'ausgelost', ausgelost_am: heute_() });
      cfg = einstellungen_();
      dabei.forEach(function (p) {
        mail_(cfg, p, 'Dein Wichtel wartet: ' + cfg.titel, 'Es ist ausgelost!',
          ['Dein Wichtel steht fest. Über den Knopf deckst du auf, wen du heuer beschenkst, und siehst den Wunschzettel.', zeile_(cfg), 'Pssst: nicht weitersagen!'], 'Wichtel aufdecken');
      });
      msg = 'Ausgelost! ' + dabei.length + ' Mails sind unterwegs.';
    }
  }

  if (a === 'newRound') {
    const archiviert = archiviere_(cfg, leute);
    leute.forEach(function (p) {
      p.status = ''; p.wunsch_da = ''; p.eingeladen_am = ''; p.erinnert_am = ''; p.wunsch_mail_am = ''; p.wunsch = ''; p.wichtelkind = '';
    });
    speicherePersonen_(leute);
    setze_({ phase: 'offen', ausgelost_am: '', datum: Utilities.formatDate(new Date(), 'Europe/Vienna', 'yyyy') + '-12-24' });
    msg = 'Neue Runde angelegt. Zusagen und Wunschzettel sind geleert, Namen und Paare sind geblieben. Prüf den Tag der Bescherung und schick die Einladungen los.'
      + (archiviert ? ' Die Auslosung von ' + archiviert + ' steht jetzt unter „Frühere Jahre“.' : '');
  }

  if (a === 'reset') {
    leute.forEach(function (p) { p.wichtelkind = ''; });
    speicherePersonen_(leute);
    setze_({ phase: 'offen', ausgelost_am: '' });
    cfg = einstellungen_(); msg = 'Auslosung zurückgesetzt. Es wurde niemand benachrichtigt.';
  }

  return {
    ok: true, msg: msg, art: art,
    state: {
      role: 'admin', phase: cfg.phase, drawnAt: cfg.ausgelost_am, history: verlauf_(cfg, leute), config: oeffentlich_(cfg), blocks: JSON.parse(cfg.sperren || '[]'),
      people: leute.map(function (p) {
        return { id: p.id, name: p.name, email: p.email, phone: p.telefon, wa: whatsapp_(cfg, p), group: p.gruppe, status: p.status, hasWish: p.wunsch_da === 'ja', invitedAt: p.eingeladen_am, remindedAt: p.erinnert_am };
      })
    }
  };
}

/* ---------- Frühere Jahre ---------- */
// Wer wen hatte, wird erst nach dem Jahreswechsel lesbar: vorher bleibt die Zuteilung verschlüsselt bei den Personen.
function aktuellePaare_(leute) {
  const aus = [];
  leute.forEach(function (g) {
    if (!g.wichtelkind) return;
    let zid;
    try { zid = entschluesseln_(g.wichtelkind, 'ziel:' + g.schluessel); } catch (e) { return; }
    const z = leute.filter(function (p) { return p.id === zid; })[0];
    if (z) aus.push({ gid: g.id, g: g.name, rid: z.id, r: z.name });
  });
  return aus;
}
function rundenJahr_(cfg) {
  const j = Number(String(cfg.ausgelost_am || '').slice(0, 4));
  return cfg.phase === 'ausgelost' && j && j < jahr_() ? j : 0;   // nur abgeschlossene Jahre
}
function verlauf_(cfg, leute) {
  const jahre = {};
  const sh = blatt_(BLATT_V);
  if (sh) sh.getDataRange().getDisplayValues().slice(1).forEach(function (z) {
    if (z[0]) (jahre[z[0]] = jahre[z[0]] || []).push({ gid: z[1], g: z[2], rid: z[3], r: z[4] });
  });
  const j = rundenJahr_(cfg);
  if (j && !jahre[j]) jahre[j] = aktuellePaare_(leute);
  return Object.keys(jahre).sort().reverse().map(function (k) { return { year: Number(k), pairs: jahre[k] }; });
}
// Schreibt die abgeschlossene Auslosung ins Blatt "Verlauf", bevor eine neue Runde sie löscht. Gibt das Jahr zurück.
function archiviere_(cfg, leute) {
  const j = rundenJahr_(cfg);
  if (!j) return 0;
  const paare = aktuellePaare_(leute);
  if (!paare.length) return 0;
  let sh = blatt_(BLATT_V);
  if (!sh) {
    sh = tabelle_().insertSheet(BLATT_V);
    sh.appendRow(['jahr', 'geber_id', 'geber', 'empfaenger_id', 'empfaenger']); sh.setFrozenRows(1);
    BLAETTER_[BLATT_V] = sh;
  }
  const schonDa = sh.getDataRange().getDisplayValues().some(function (z) { return z[0] === String(j); });
  if (!schonDa) sh.getRange(sh.getLastRow() + 1, 1, paare.length, 5).setNumberFormat('@')
    .setValues(paare.map(function (p) { return [String(j), p.gid, p.g, p.rid, p.r]; }));
  return j;
}

/* ---------- Auslosung (gleiche Funktion wie auf der Seite) ---------- */
function drawPairs(ids, verboten, ohneGegenseitig) {
  const mix = function (a) { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; } return a; };
  const darf = function (g, r) { return g !== r && !verboten[g + '>' + r]; };
  const anzahl = function (g) { return ids.filter(function (r) { return darf(g, r); }).length; };
  const geber = mix(ids.slice()).sort(function (x, y) { return anzahl(x) - anzahl(y); });
  const ziel = {}, vergeben = {}; let schritte = 0;
  function weiter(i) {
    if (i === geber.length) return true;
    if (++schritte > 200000) return false;
    const g = geber[i];
    const kand = mix(ids.filter(function (r) { return !vergeben[r] && darf(g, r) && !(ohneGegenseitig && ziel[r] === g); }));
    for (let n = 0; n < kand.length; n++) {
      ziel[g] = kand[n]; vergeben[kand[n]] = 1;
      if (weiter(i + 1)) return true;
      delete ziel[g]; delete vergeben[kand[n]];
    }
    return false;
  }
  return weiter(0) ? ziel : null;
}

function verbotenAus_(leute, sperren) {
  const v = {};
  leute.forEach(function (a) {
    leute.forEach(function (b) {
      const ga = String(a.gruppe || '').trim().toLowerCase(), gb = String(b.gruppe || '').trim().toLowerCase();
      if (a.id !== b.id && ga && ga === gb) v[a.id + '>' + b.id] = 1;
    });
  });
  (sperren || []).forEach(function (s) { v[s[0] + '>' + s[1]] = 1; v[s[1] + '>' + s[0]] = 1; });
  return v;
}

/* ---------- Mails ---------- */
function mail_(cfg, person, betreff, titel, absaetze, knopf) {
  const link = cfg.seite + '#' + person.schluessel;
  const html = '<div style="background:#0f2238;padding:28px 14px;font-family:Georgia,serif">'
    + '<div style="max-width:520px;margin:0 auto;background:#f8f0df;border-radius:10px;padding:28px 24px;color:#2b2a33">'
    + '<p style="margin:0 0 6px;color:#c2334a;font-size:14px;letter-spacing:1px">' + esc_(cfg.titel) + '</p>'
    + '<h1 style="margin:0 0 14px;font-size:26px;color:#1f4d3d">' + esc_(titel) + '</h1>'
    + '<p style="font-size:17px;margin:0 0 12px">Hallo ' + esc_(person.name) + ',</p>'
    + absaetze.filter(String).map(function (t) { return '<p style="font-size:17px;line-height:1.5;margin:0 0 12px">' + esc_(t) + '</p>'; }).join('')
    + '<p style="margin:22px 0"><a href="' + esc_(link) + '" style="background:#c2334a;color:#fff;text-decoration:none;font-weight:bold;padding:13px 22px;border-radius:8px;display:inline-block;font-family:Arial,sans-serif">' + esc_(knopf) + '</a></p>'
    + '<p style="font-size:13px;color:#6a6258;margin:0">Falls der Knopf nicht geht, kopiere diese Adresse in deinen Browser:<br>' + esc_(link) + '</p>'
    + '</div></div>';
  MailApp.sendEmail({ to: person.email, subject: betreff, name: cfg.titel,
    body: 'Hallo ' + person.name + ',\n\n' + absaetze.filter(String).join('\n\n') + '\n\n' + knopf + ': ' + link, htmlBody: html });
}
function whatsapp_(cfg, p) {
  let nr = String(p.telefon || '').replace(/\D/g, '');
  if (!nr || !cfg.seite) return '';
  if (nr.indexOf('00') === 0) nr = nr.slice(2); else if (nr.charAt(0) === '0') nr = '43' + nr.slice(1); // 0664… wird zu 43664…
  const text = cfg.phase === 'ausgelost'
    ? 'Hallo ' + p.name + '! Beim ' + cfg.titel + ' ist ausgelost. Hier deckst du deinen Wichtel auf (bitte nicht weiterleiten): '
    : 'Hallo ' + p.name + '! Du bist eingeladen: ' + cfg.titel + '. Über deinen persönlichen Link sagst du zu und schreibst deinen Wunschzettel (bitte nicht weiterleiten): ';
  return 'https://wa.me/' + nr + '?text=' + encodeURIComponent(text + cfg.seite + '#' + p.schluessel);
}
function zeile_(cfg) {
  const t = [];
  if (cfg.budget) t.push('Richtwert: ' + cfg.budget);
  if (cfg.datum) t.push('Bescherung: ' + cfg.datum.split('-').reverse().join('.'));
  if (cfg.ort) t.push('Ort: ' + cfg.ort);
  return t.join(' · ');
}
function braucheSeite_(cfg) {
  if (!cfg.seite) throw new Error('Die Adresse der Wichtel-Seite fehlt noch. Öffne die Verwaltung einmal über die echte Seite.');
}

/* ---------- Tabelle ---------- */
// Pro Aufruf wird die Tabelle nur einmal geöffnet und die Einstellungen nur einmal gelesen: das spart Sekunden.
let SS_ = null, CFG_ = null, CFG_ZEILEN_ = null;
const BLAETTER_ = {};
function tabelle_(anlegen) {
  if (SS_) return SS_;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('TABELLE');
  if (id) return (SS_ = SpreadsheetApp.openById(id));
  if (!anlegen) throw new Error('Bitte zuerst die Funktion "einrichten" ausführen.');
  SS_ = SpreadsheetApp.create('Wichteln – Daten');
  props.setProperty('TABELLE', SS_.getId());
  return SS_;
}
function blatt_(name) {
  return BLAETTER_[name] || (BLAETTER_[name] = tabelle_().getSheetByName(name));
}
function einstellungen_() {
  if (CFG_) return CFG_;
  const sh = blatt_(BLATT_E);
  if (!sh) throw new Error('Bitte zuerst die Funktion "einrichten" ausführen.');
  CFG_ = {}; CFG_ZEILEN_ = [];
  sh.getDataRange().getDisplayValues().forEach(function (z) { if (z[0]) { CFG_[z[0]] = z[1]; CFG_ZEILEN_.push(z[0]); } });
  return CFG_;
}
// setze_('phase', 'offen') oder setze_({ phase: 'offen', ausgelost_am: '' }) – schreibt alles in einem Rutsch.
function setze_(a, b) {
  const neu = typeof a === 'object' ? a : {};
  if (typeof a !== 'object') neu[a] = b;
  const cfg = einstellungen_();
  Object.keys(neu).forEach(function (k) { if (CFG_ZEILEN_.indexOf(k) < 0) CFG_ZEILEN_.push(k); cfg[k] = String(neu[k]); });
  blatt_(BLATT_E).getRange(1, 1, CFG_ZEILEN_.length, 2).setNumberFormat('@')
    .setValues(CFG_ZEILEN_.map(function (k) { return [k, cfg[k]]; }));
}
function personen_() {
  const sh = blatt_(BLATT_P);
  const werte = sh.getDataRange().getDisplayValues();
  return werte.slice(1).filter(function (z) { return z[0]; }).map(function (z) {
    const p = {}; SPALTEN.forEach(function (s, i) { p[s] = z[i] || ''; }); return p;
  });
}
function speicherePersonen_(leute) {
  const sh = blatt_(BLATT_P);
  const letzte = sh.getLastRow();
  if (letzte > 1) sh.getRange(2, 1, letzte - 1, SPALTEN.length).clearContent();
  if (!leute.length) return;
  sh.getRange(2, 1, leute.length, SPALTEN.length).setNumberFormat('@')
    .setValues(leute.map(function (p) { return SPALTEN.map(function (s) { return String(p[s] || ''); }); }));
}
function oeffentlich_(cfg) {
  return { title: cfg.titel, budget: cfg.budget, date: cfg.datum, place: cfg.ort, text: cfg.text };
}
function wunschVon_(p) {
  if (!p.wunsch) return null;
  try { return JSON.parse(entschluesseln_(p.wunsch, 'wunsch')); } catch (e) { return null; }
}

/* ---------- Verschlüsselung: damit in der Tabelle nichts im Klartext steht ---------- */
function strom_(zweck, laenge) {
  const geheim = PropertiesService.getScriptProperties().getProperty('GEHEIM');
  if (!geheim) throw new Error('Bitte zuerst die Funktion "einrichten" ausführen.');
  let aus = [];
  for (let n = 0; aus.length < laenge; n++) aus = aus.concat(Utilities.computeHmacSha256Signature(zweck + ':' + n, geheim));
  return aus.slice(0, laenge);
}
function verschluesseln_(text, zweck) {
  const salz = schluessel_().slice(0, 12);
  const bytes = Utilities.newBlob(text).getBytes();
  const s = strom_(zweck + ':' + salz, bytes.length);
  return salz + '.' + Utilities.base64Encode(bytes.map(function (b, i) { return b ^ s[i]; }));
}
function entschluesseln_(wert, zweck) {
  const teile = String(wert).split('.');
  const bytes = Utilities.base64Decode(teile[1]);
  const s = strom_(zweck + ':' + teile[0], bytes.length);
  return Utilities.newBlob(bytes.map(function (b, i) { return b ^ s[i]; })).getDataAsString();
}

/* ---------- Kleinkram ---------- */
function schluessel_() { return Utilities.getUuid().replace(/-/g, ''); }
function heute_() { return Utilities.formatDate(new Date(), 'Europe/Vienna', 'yyyy-MM-dd'); }
function kurz_(t, n) { return String(t == null ? '' : t).trim().slice(0, n); }
function esc_(t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
