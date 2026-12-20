/*
 * БАЗА СПИСАНИЙ — серверная часть (Google Apps Script)
 * Хранит данные в этой же Google Таблице, в листах:
 * "Номенклатура", "Записи" и "Пользователи" (создаются автоматически при первом запуске).
 *
 * Вход: каждый пользователь выбирает своё имя и вводит PIN.
 * Сервер выдаёт токен, без него данные не читаются и не пишутся.
 * Автор записи проставляется сервером по токену, а не телефоном.
 */

var NOM_SHEET = 'Номенклатура';
// hidden: "да" — позиция скрыта из списка для ввода, но её старые списания остаются с названием
var NOM_HEADERS = ['id', 'name', 'category', 'unit', 'defaultStatya', 'type', 'code', 'hidden'];
var REC_SHEET = 'Записи';
var REC_HEADERS = ['id', 'nomenclatureId', 'statya', 'date', 'qty', 'status', 'createdAt', 'author'];
var USR_SHEET = 'Пользователи';
// role (можно писать по-русски):
//   admin / админ         — видит всё, может удалять чужие записи
//   buh / бухгалтер       — только вкладки «Для бухгалтера» и «Проведено»
//   cook / повар (или пусто) — ввод списаний, удаляет только свои записи
// active: пусто или "да" — работает; "нет" — вход закрыт (уволился и т.п.)
var USR_HEADERS = ['name', 'pin', 'role', 'active'];

var MAX_PIN_FAILS = 5;          // столько неверных PIN подряд...
var PIN_LOCK_SECONDS = 600;     // ...и вход для этого имени закрыт на 10 минут

function debugCheckIconTag() {
  var template = HtmlService.createTemplateFromFile('Index');
  template.execUrl = ScriptApp.getService().getUrl();
  var out = template.evaluate();
  var html = out.getContent();
  var hasIcon = html.indexOf('apple-touch-icon') !== -1;
  var snippet = html.substring(html.indexOf('<head>'), html.indexOf('<head>') + 800);
  Logger.log('apple-touch-icon tag present: ' + hasIcon);
  Logger.log('HEAD snippet:\n' + snippet);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return handleApi_(e.parameter.action, e.parameter, e.parameter.token);
  }
  var template = HtmlService.createTemplateFromFile('Index');
  template.execUrl = ScriptApp.getService().getUrl();
  return template.evaluate()
    .setTitle('BAZA SPISANIYA — Olly')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return handleApi_(body.action, body.payload || {}, body.token);
}

function handleApi_(action, payload, token) {
  var result;
  try {
    // без входа доступны только список имён и сам вход
    if (action === 'listUsers') result = listUsers();
    else if (action === 'login') result = login(payload.name, payload.pin);
    else {
      var user = userFromToken_(token);
      if (!user) {
        result = { error: 'auth' };
      }
      else if (action === 'getData') result = getData(user);
      else if (user.role === 'buh' && action !== 'markProcessed') result = { error: 'forbidden', message: 'Нет доступа' };
      else if (action === 'addNomenclature') result = addNomenclature(payload);
      else if (action === 'setHidden') result = user.role === 'admin' ? setHidden(payload.id, payload.hidden) : { error: 'forbidden', message: 'Скрывать позиции может только админ' };
      else if (action === 'removeNomenclature') result = user.role === 'admin' ? removeNomenclature(payload.id) : { error: 'forbidden', message: 'Удалять позиции может только админ' };
      else if (action === 'addRecord') result = addRecord(payload, user);
      else if (action === 'deleteRecord') result = deleteRecord(payload.id, user);
      else if (action === 'markProcessed') result = markProcessed(payload.ids || []);
      else result = { error: 'unknown action: ' + action };
    }
  } catch (err) {
    result = { error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < headers.length) {
    // лист создан старой версией — дописываем недостающие заголовки (например, "author")
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

// Гарантирует, что мутации (добавление/удаление/изменение строк) выполняются строго по очереди,
// а не параллельно — иначе при быстрых последовательных запросах номера строк могут "съехать"
// между чтением и удалением, и в итоге удалится не та строка.
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function rowsToObjects_(vals, keys) {
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var row = vals[i];
    if (!row[0]) continue;
    var obj = {};
    for (var j = 0; j < keys.length; j++) obj[keys[j]] = row[j] === undefined ? '' : row[j];
    out.push(obj);
  }
  return out;
}

// ---------- ПОЛЬЗОВАТЕЛИ И ВХОД ----------

function readUsers_() {
  var sh = getSheet_(USR_SHEET, USR_HEADERS);
  var vals = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var name = String(vals[i][0] || '').trim();
    if (!name) continue;
    var active = String(vals[i][3] || '').trim().toLowerCase();
    out.push({
      name: name,
      pin: String(vals[i][1] || '').trim(),
      role: normRole_(vals[i][2]),
      active: active !== 'нет' && active !== 'no'
    });
  }
  return out;
}

function normRole_(v) {
  v = String(v || '').trim().toLowerCase();
  if (v === 'admin' || v === 'админ') return 'admin';
  if (v === 'buh' || v === 'бухгалтер') return 'buh';
  return 'cook';
}

function findUser_(name) {
  var users = readUsers_();
  for (var i = 0; i < users.length; i++) {
    if (users[i].name === name && users[i].active) return users[i];
  }
  return null;
}

function listUsers() {
  return { users: readUsers_().filter(function (u) { return u.active; }).map(function (u) { return u.name; }) };
}

function secret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('AUTH_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('AUTH_SECRET', s);
  }
  return s;
}

// Подпись зависит от PIN: сменил PIN в таблице — старый вход на телефоне перестаёт работать.
function sign_(name, pin) {
  var raw = Utilities.computeHmacSha256Signature(name + '\n' + pin, secret_());
  return Utilities.base64EncodeWebSafe(raw).replace(/=+$/, '');
}

function makeToken_(user) {
  return Utilities.base64EncodeWebSafe(Utilities.newBlob(user.name).getBytes()).replace(/=+$/, '') +
    '.' + sign_(user.name, user.pin);
}

function userFromToken_(token) {
  if (!token) return null;
  var parts = String(token).split('.');
  if (parts.length !== 2) return null;
  var name;
  try {
    var b64 = parts[0] + '==='.slice((parts[0].length + 3) % 4);
    name = Utilities.newBlob(Utilities.base64DecodeWebSafe(b64)).getDataAsString();
  } catch (err) { return null; }
  var user = findUser_(name);
  if (!user || !user.pin) return null;
  if (sign_(user.name, user.pin) !== parts[1]) return null;
  return user;
}

function login(name, pin) {
  name = String(name || '').trim();
  pin = String(pin || '').trim();
  var cache = CacheService.getScriptCache();
  var failKey = 'fails_' + Utilities.base64EncodeWebSafe(Utilities.newBlob(name).getBytes());
  var fails = parseInt(cache.get(failKey) || '0', 10);
  if (fails >= MAX_PIN_FAILS) {
    return { error: 'locked', message: 'Слишком много неверных попыток. Подожди 10 минут.' };
  }
  var user = findUser_(name);
  if (!user || !user.pin || user.pin !== pin) {
    cache.put(failKey, String(fails + 1), PIN_LOCK_SECONDS);
    return { error: 'bad_pin', message: 'Неверный PIN' };
  }
  cache.remove(failKey);
  return { token: makeToken_(user), user: { name: user.name, role: user.role } };
}

// ---------- ЧТЕНИЕ ----------

function getData(user) {
  seedIfEmpty_();
  var nomSheet = getSheet_(NOM_SHEET, NOM_HEADERS);
  var recSheet = getSheet_(REC_SHEET, REC_HEADERS);
  var nom = rowsToObjects_(nomSheet.getDataRange().getValues(), NOM_HEADERS);
  var rec = rowsToObjects_(recSheet.getDataRange().getValues(), REC_HEADERS);
  rec.forEach(function (r) {
    if (Object.prototype.toString.call(r.date) === '[object Date]') {
      r.date = Utilities.formatDate(r.date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
  });
  return {
    nomenclature: nom,
    records: rec,
    me: { name: user.name, role: user.role },
    users: listUsers().users
  };
}

// ---------- НОМЕНКЛАТУРА ----------

function addNomenclature(item) {
  return withLock_(function(){
    var sh = getSheet_(NOM_SHEET, NOM_HEADERS);
    sh.appendRow([item.id, item.name, item.category, item.unit, item.defaultStatya, item.type, item.code || '']);
    return true;
  });
}

function setHidden(id, hidden) {
  return withLock_(function(){
    var sh = getSheet_(NOM_SHEET, NOM_HEADERS);
    var vals = sh.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      if (vals[i][0] === id) { sh.getRange(i + 1, 8).setValue(hidden ? 'да' : ''); return true; } // колонка 8 = hidden
    }
    return { error: 'not_found', message: 'Позиция не найдена' };
  });
}

function removeNomenclature(id) {
  return withLock_(function(){
    var sh = getSheet_(NOM_SHEET, NOM_HEADERS);
    var vals = sh.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      if (vals[i][0] === id) { sh.deleteRow(i + 1); break; }
    }
    return true;
  });
}

// ---------- ЗАПИСИ СПИСАНИЙ ----------

function addRecord(rec, user) {
  return withLock_(function(){
    var sh = getSheet_(REC_SHEET, REC_HEADERS);
    // автор — всегда тот, кто вошёл, что бы ни прислал телефон
    sh.appendRow([rec.id, rec.nomenclatureId, rec.statya, rec.date, rec.qty, rec.status, rec.createdAt, user.name]);
    return { author: user.name };
  });
}

function deleteRecord(id, user) {
  return withLock_(function(){
    var sh = getSheet_(REC_SHEET, REC_HEADERS);
    var vals = sh.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      if (vals[i][0] === id) {
        var author = String(vals[i][7] || '');
        if (user.role !== 'admin' && author !== user.name) {
          return { error: 'forbidden', message: 'Удалять можно только свои записи' };
        }
        sh.deleteRow(i + 1);
        break;
      }
    }
    return true;
  });
}

function markProcessed(ids) {
  return withLock_(function(){
    var sh = getSheet_(REC_SHEET, REC_HEADERS);
    var vals = sh.getDataRange().getValues();
    var idSet = {};
    ids.forEach(function (id) { idSet[id] = true; });
    for (var i = 1; i < vals.length; i++) {
      if (idSet[vals[i][0]]) sh.getRange(i + 1, 6).setValue('processed'); // колонка 6 = status
    }
    return true;
  });
}

// ---------- НАЧАЛЬНЫЙ КАТАЛОГ (только если лист пустой) ----------

function seedIfEmpty_() {
  var sh = getSheet_(NOM_SHEET, NOM_HEADERS);
  if (sh.getLastRow() > 1) return;
  var seed = [
    ["Картофель","ОВОЩИ","кг","Стафф","товар"],
    ["Капуста белокочанная","ОВОЩИ","кг","Стафф","товар"],
    ["Лук репчатый","ОВОЩИ","кг","Стафф","товар"],
    ["Огурцы","ОВОЩИ","кг","Стафф","товар"]
  ];
  seed.forEach(function (r, i) {
    sh.appendRow(["seed_" + i, r[0], r[1], r[2], r[3], r[4], '']);
  });
}

// ---------- ЗАПУСТИТЬ ОДИН РАЗ РУКАМИ ИЗ РЕДАКТОРА ----------
// Создаёт лист "Пользователи" (если его нет) и колонку "author" в "Записях".
// Если лист пустой — вписывает туда START_USERS. Уже заполненный лист не трогает.
// PIN-коды сюда вписываются только в редакторе Apps Script, в репозиторий их не коммитить.
var START_USERS = [
  // ['Имя', 'PIN', 'admin | buh | cook']
];

function setupUsers() {
  var usr = getSheet_(USR_SHEET, USR_HEADERS);
  usr.getRange('B:B').setNumberFormat('@'); // PIN как текст, иначе "0123" превратится в 123
  if (usr.getLastRow() <= 1 && START_USERS.length) {
    usr.getRange(2, 1, START_USERS.length, 4).setValues(START_USERS.map(function (u) {
      return [u[0], String(u[1]), u[2], 'да'];
    }));
  }
  getSheet_(REC_SHEET, REC_HEADERS);
  secret_();
  Logger.log('Готово. Пользователей в листе "' + USR_SHEET + '": ' + (usr.getLastRow() - 1));
}
