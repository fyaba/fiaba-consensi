// Richiede la funzione esistente avvisaSeRilevante(data) nel progetto Apps Script.
var REQUIRED_FIELDS_COMMON = [
  'nome', 'cognome', 'cellulare', 'data_nascita', 'luogo_nascita',
  'indirizzo', 'comune', 'email', 'nazionalita',
  'gravidanza_allattamento', 'anticoagulanti', 'allergie', 'diabete', 'cheloidi',
  'epilessia', 'patologie_cardiache', 'patologie_dermatologiche',
  'consenso_trattamento_dati', 'firma_base64'
];

function doGet(e) {
  return jsonResponse_({ ok: true, status: 'FIABA Consensi endpoint attivo' });
}

function doPost(e) {
  var body = e && e.postData && e.postData.contents;
  if (!body || body.length > 1000000) return jsonResponse_({ok:false, error:'Invio non valido'});
  var data;
  try {
    data = JSON.parse(body);
  } catch (err) {
    return jsonResponse_({ok:false, error:'JSON non valido'});
  }
  if (!data || typeof data !== 'object' || Array.isArray(data) || data.sito_web)
    return jsonResponse_({ok:false, error:'Modulo non valido'});

  var missing = REQUIRED_FIELDS_COMMON.filter(function (field) {
    var value = data[field];
    return typeof value !== 'string' || value.trim() === '';
  });

  if (missing.length > 0) {
    return jsonResponse_({ ok: false, error: 'Campi obbligatori mancanti', campi: missing });
  }

  var recapiti = [];
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.email.trim())) recapiti.push('email');
  if (!/^\+?\d{6,15}$/.test(telefono_(data.cellulare))) recapiti.push('cellulare');
  if (recapiti.length) return jsonResponse_({ok:false, error:'Controlla i recapiti', campi:recapiti});
  var domande = ['gravidanza_allattamento', 'anticoagulanti', 'allergie', 'diabete',
    'cheloidi', 'epilessia', 'patologie_cardiache', 'patologie_dermatologiche'];
  if (domande.some(function (key) { return !/^(SI|NO)$/.test(data[key]); }) ||
      (data.allergie === 'SI' && !String(data.allergie_dettaglio || '').trim()))
    return jsonResponse_({ok:false, error:'Verifica le risposte sulla salute'});

  var birth = String(data.data_nascita);
  var birthDate = new Date(birth + 'T12:00:00Z');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(birth) || isNaN(birthDate.getTime()) ||
      birthDate.toISOString().slice(0, 10) !== birth || birth < '1900-01-01' ||
      birth >= Utilities.formatDate(new Date(), 'Europe/Rome', 'yyyy-MM-dd')) {
    return jsonResponse_({ok:false, error:'Data non valida', campi:['data_nascita']});
  }
  if (data.consenso_trattamento_dati !== 'SI' ||
      !/^data:image\/png;base64,[A-Za-z0-9+/]+=*$/.test(data.firma_base64))
    return jsonResponse_({ok:false, error:'Verifica consenso e firma'});

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var row = [
    new Date(),
    data.nome, data.cognome, data.data_nascita, data.luogo_nascita,
    data.indirizzo || '', data.comune || '', data.cellulare, data.email || '', data.nazionalita,
    data.gravidanza_allattamento, data.anticoagulanti, data.allergie,
    data.allergie_dettaglio || '', data.diabete, data.cheloidi, data.epilessia,
    data.patologie_cardiache, data.patologie_dermatologiche,
    data.farmaci_in_uso || '', data.altro || '',
    data.consenso_trattamento_dati,
    data.comunicazioni_commerciali || '', data.immagini_solo_opera || '',
    data.immagini_corpo_visibile || '', data.immagini_completa || '',
    'NO',
    data.firma_base64
  ];

  // ID_INVIO (colonna AC): un codice per compilazione, generato dal form.
  // Se la risposta si perde per strada e il form rimanda, lo stesso codice
  // dice che la riga c'e' gia': si risponde ok senza riscrivere (02/10/2026).
  // Senza codice (pagina vecchia in cache) si comporta come prima.
  var idInvio = String(data.id_invio || '');
  if (!/^[A-Za-z0-9-]{8,64}$/.test(idInvio)) idInvio = '';
  row.push(idInvio);

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return jsonResponse_({ ok: false, error: 'Server occupato, riprova' });
  }
  var nuovo = false;
  try {
    if (!sheet.getRange(1, 29).getValue()) sheet.getRange(1, 29).setValue('ID_INVIO');
    if (!idInvio || !giaSalvato_(sheet, idInvio)) {
      var cache = CacheService.getScriptCache();
      var minuto = 'invii_' + Math.floor(Date.now() / 60000);
      var count = Number(cache.get(minuto) || 0);
      if (count >= 20) return jsonResponse_({ok:false, error:'Troppi invii, riprova fra un minuto'});
      row[26] = giaPresente_(sheet, data.email, data.cellulare) ? 'SI' : 'NO';
      sheet.appendRow(row.map(function (value) {
        return typeof value === 'string' && /^[=+@-]/.test(value) ? "'" + value : value;
      }));
      SpreadsheetApp.flush();
      cache.put(minuto, String(count + 1), 60);
      nuovo = true;
    }
  } finally {
    lock.releaseLock();
  }

  // Il dato e' salvato: da qui in poi nulla puo' farlo perdere.
  // La notifica parte solo alla prima scrittura, mai su un rinvio.
  if (nuovo) avvisaSeRilevante(data);

  return jsonResponse_({ ok: true });
}

function giaSalvato_(sheet, id) {
  var ultima = sheet.getLastRow();
  if (ultima < 2) return false;
  var ids = sheet.getRange(2, 29, ultima - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) return true;
  }
  return false;
}

function telefono_(value) {
  return String(value).replace(/[\s().-]/g, '').replace(/^(?:\+39|0039)/, '');
}

function giaPresente_(sheet, email, cellulare) {
  var rows = sheet.getLastRow() - 1;
  if (rows < 1) return false;
  var mail = String(email).trim().toLowerCase();
  var phone = telefono_(cellulare);
  return sheet.getRange(2, 8, rows, 2).getDisplayValues().some(function (pair) {
    return (phone && telefono_(pair[0]) === phone) ||
      (mail && String(pair[1]).trim().toLowerCase() === mail);
  });
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
