/* Zlecenie prac niebezpiecznych – dodatek do Outlooka.
   Dane osobowe (adresaci, pracownicy) NIE są zapisane w tym pliku –
   trzymane są w ustawieniach dodatku w skrzynce użytkownika (roamingSettings). */

var GODZINY_ZMIAN = { I: '06:00 - 14:00', II: '14:00 - 22:00', III: '22:00 - 06:00' };
var DOMYSLNY_TEMAT = '{DATA} - Zmiana {ZMIANA} - Polecenie pracy szczególnie niebezpiecznej';
var ZNACZNIK = 'Pracownicy wyznaczeni do prac';

function zmianaAuto(d) {
  var m = d.getHours() * 60 + d.getMinutes();
  if (m >= 330 && m <= 480) return 'I';     // 05:30–08:00
  if (m >= 780 && m <= 900) return 'II';    // 13:00–15:00
  if (m >= 1200) return 'III';              // 20:00–24:00
  return null;
}
function dataTxt(d) {
  function p(n) { return (n < 10 ? '0' : '') + n; }
  return p(d.getDate()) + '.' + p(d.getMonth() + 1) + '.' + d.getFullYear();
}
function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function linie(s) {
  return String(s || '').split(/[\r\n;]+/).map(function (x) { return x.trim(); }).filter(Boolean);
}
function adresaci(s) {
  return linie(s).map(function (x) {
    var m = x.match(/^(.*?)\s*<\s*([^>]+)\s*>$/);
    if (m) return { displayName: m[1].replace(/^"|"$/g, '') || m[2], emailAddress: m[2] };
    return { displayName: x, emailAddress: x };
  });
}
function ustawienia() {
  var rs = Office.context.roamingSettings;
  return {
    temat: rs.get('temat') || DOMYSLNY_TEMAT,
    doo: rs.get('do') || '',
    dw: rs.get('dw') || '',
    pracownicy: rs.get('pracownicy') || '',
    nadzor: rs.get('nadzor') || ''
  };
}

var F = 'font-family:Aptos,Calibri,Arial,sans-serif;font-size:12pt;color:#242424;';
var TD = 'border:1pt solid #000;padding:0 5.4pt;vertical-align:top;' + F;

function trescHtml(data, godziny, u) {
  var prac = linie(u.pracownicy);
  var wiersze = prac.concat(['', '']);
  var h = '';
  h += '<div style="' + F + '">';
  h += '<p style="margin:0;' + F + '">Pracownicy wyznaczeni do prac:</p>';
  h += '<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;">';
  h += '<tr><td style="' + TD + 'width:84.75pt;">Data:</td>' +
       '<td style="' + TD + 'width:70.9pt;">Godziny:</td>' +
       '<td style="' + TD + 'width:134.65pt;">Na wysokości:</td>' +
       '<td style="' + TD + 'width:127pt;">Inne………………<br>(<i>wpisać jakie</i>)</td></tr>';
  for (var i = 0; i < wiersze.length; i++) {
    h += '<tr>';
    if (i === 0) {
      h += '<td rowspan="' + wiersze.length + '" style="' + TD + '">' + esc(data) + '</td>';
      h += '<td rowspan="' + wiersze.length + '" style="' + TD + '">' + esc(godziny) + '</td>';
    }
    h += '<td style="' + TD + '">' + (wiersze[i] ? esc(wiersze[i]) : '&nbsp;') + '</td>';
    h += '<td style="' + TD + '">&nbsp;</td></tr>';
  }
  h += '</table>';
  h += '<p style="margin:0;">&nbsp;</p>';
  h += '<p style="margin:0;' + F + '">Przypominam o zachowaniu szczególnej ostrożności podczas wykonywania prac oraz zastosowania się do poniższego instruktażu:</p>';
  h += '<p style="margin:0;">&nbsp;</p>';
  h += '<p style="margin:0;' + F + '"><b>I. Na wysokości (prace powyżej 1metra)</b></p>';
  h += '<ol style="' + F + '">' +
       '<li>Dobrać odpowiedni sprzęt do prac na wysokości (drabina, podnośnik koszowy, nożycowy)</li>' +
       '<li>Sprawdzić stan techniczny używanego sprzętu' +
         '<ul><li>Dla podnośnika uzupełnić listę kontrolną</li></ul></li>' +
       '<li>Zabezpieczyć miejsce pracy przed dostępem osób postronnych</li>' +
       '<li>Wykonać pracę i odstawić sprzęt na miejsce</li></ol>';
  h += '<ul style="' + F + '">' +
       '<li>Nie wolno wchodzić na pojemniki, stosy palet ani inne powierzchnie nieprzeznaczone na pobyt ludzi</li>' +
       '<li>Tam, gdzie to możliwe, należy używać środków ochrony indywidualnej chroniącymi przed upadkiem</li>' +
       '<li>Jeśli pracownik ma wątpliwości jak bezpiecznie wykonać zadanie, powinien poinformować o tym swojego bezpośredniego przełożonego (kierownik zmiany, zastępca kierownika zmiany)</li>' +
       '<li>Podczas korzystania z drabin, należy stosować się do Instrukcji <b>BHP_01v2.00 - Praca na drabinach</b></li></ul>';
  h += '<p style="margin:0;">&nbsp;</p>';
  h += '<p style="margin:0;' + F + '">Za nadzór nad wykonaniem prac w sposób bezpieczny odpowiedzialni będą:</p>';
  linie(u.nadzor).forEach(function (n) { h += '<p style="margin:0;' + F + '">' + esc(n) + '</p>'; });
  h += '<p style="margin:0;">&nbsp;</p>';
  h += '</div>';
  return h;
}

function komunikat(tekst, blad) {
  var item = Office.context.mailbox.item;
  var opcje = blad
    ? { type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage, message: tekst }
    : { type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage, message: tekst, icon: 'Icon.16', persistent: false };
  item.notificationMessages.replaceAsync('zlecenie', opcje);
}

function wypelnij(event, zmiana) {
  var item = Office.context.mailbox.item;
  var teraz = new Date();
  if (!zmiana) zmiana = zmianaAuto(teraz);
  if (!zmiana) {
    komunikat('Jesteś poza oknami czasowymi zmian. Wybierz zmianę z menu „Zlecenie prac” (Zmiana I / II / III).', true);
    event.completed();
    return;
  }
  var u = ustawienia();
  if (!u.pracownicy && !u.doo) {
    komunikat('Najpierw uzupełnij ustawienia: menu „Zlecenie prac” → „Ustawienia”.', true);
    event.completed();
    return;
  }
  var data = dataTxt(teraz);
  var godziny = GODZINY_ZMIAN[zmiana];
  var temat = u.temat.replace(/\{DATA\}/g, data).replace(/\{ZMIANA\}/g, zmiana);

  var zadania = 0, bledy = [];
  function koniec(r, co) {
    if (r && r.status === Office.AsyncResultStatus.Failed) bledy.push(co + ': ' + r.error.message);
    if (--zadania === 0) {
      if (bledy.length) komunikat('Nie wszystko się udało – ' + bledy.join('; '), true);
      else komunikat('Uzupełniono zlecenie: ' + data + ', zmiana ' + zmiana + ' (' + godziny + ').', false);
      event.completed();
    }
  }
  zadania = 4;
  item.subject.setAsync(temat, function (r) { koniec(r, 'temat'); });
  item.to.setAsync(adresaci(u.doo), function (r) { koniec(r, 'Do'); });
  item.cc.setAsync(adresaci(u.dw), function (r) { koniec(r, 'DW'); });
  item.body.getAsync(Office.CoercionType.Text, function (r) {
    if (r.status === Office.AsyncResultStatus.Succeeded && r.value.indexOf(ZNACZNIK) !== -1) {
      bledy.push('treść była już wstawiona – zaktualizowano tylko temat i adresatów (w razie potrzeby popraw datę/godziny w tabeli ręcznie)');
      koniec(null);
      return;
    }
    item.body.prependAsync(trescHtml(data, godziny, u), { coercionType: Office.CoercionType.Html },
      function (r2) { koniec(r2, 'treść'); });
  });
}

function wypelnijAuto(event) { wypelnij(event, null); }
function wypelnijI(event)    { wypelnij(event, 'I'); }
function wypelnijII(event)   { wypelnij(event, 'II'); }
function wypelnijIII(event)  { wypelnij(event, 'III'); }

if (typeof Office !== 'undefined') {
  Office.onReady(function () {
    if (Office.actions && Office.actions.associate) {
      Office.actions.associate('wypelnijAuto', wypelnijAuto);
      Office.actions.associate('wypelnijI', wypelnijI);
      Office.actions.associate('wypelnijII', wypelnijII);
      Office.actions.associate('wypelnijIII', wypelnijIII);
    }
  });
}
