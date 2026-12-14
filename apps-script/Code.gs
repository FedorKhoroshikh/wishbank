/**
 * Банк желаний — серверная часть (Google Apps Script).
 * Данные хранятся в таблице, к которой привязан скрипт:
 *   лист «Люди»    — id, имя, дата
 *   лист «Желания» — id, автор, текст, ссылка, комментарий, кто_взял, выполнено, дата
 * Автор желания никогда не получает с сервера информацию о брони своего желания.
 */

// Адрес страницы на GitHub Pages — нужен, чтобы собрать личные ссылки участников.
var SITE_URL = 'https://fedorkhoroshikh.github.io/wishbank/';

// Пароль для страницы управления (admin.html) хранится НЕ в коде (код публичный),
// а в свойствах скрипта: Apps Script → ⚙️ Настройки проекта → Свойства скрипта → ADMIN_KEY.
function adminKey_() { return PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || ''; }

var PEOPLE = 'Люди';
var WISHES = 'Желания';
var P_HEAD = ['id', 'имя', 'дата', 'личная ссылка', 'фото'];
var W_HEAD = ['id', 'автор', 'текст', 'ссылка', 'комментарий', 'кто_взял', 'выполнено', 'дата', 'фото', 'удалено'];
var MAX_PHOTOS = 4;

// Старая ссылка …/exec теперь просто ведёт на сайт.
function doGet(e) {
  var u = (e && e.parameter && e.parameter.u) ? '?u=' + encodeURIComponent(String(e.parameter.u)) : '';
  var url = SITE_URL + u;
  return HtmlService.createHtmlOutput(
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<p style="font:18px sans-serif;padding:24px">Банк желаний переехал: <a href="' + url + '" target="_top">открыть</a></p>'
  ).setTitle('Банк желаний');
}

// API для страницы на GitHub Pages: POST с JSON {action, args}.
var ACTIONS = {
  register: register, listPeople: listPeople, getState: getState, addWish: addWish, editWish: editWish, deleteWish: deleteWish,
  addPhoto: addPhoto, removePhoto: removePhoto,
  reserve: reserve, unreserve: unreserve, setDone: setDone,
  listComments: listComments, addComment: addComment, deleteComment: deleteComment, editComment: editComment,
  updateProfile: updateProfile,
  addDish: addDish, listDishComments: listDishComments, addDishComment: addDishComment,
  editDishComment: editDishComment, deleteDishComment: deleteDishComment, editDish: editDish, deleteDish: deleteDish, setDishPhoto: setDishPhoto, removeDishPhoto: removeDishPhoto, setAvatar: setAvatar, removeAvatar: removeAvatar,
  adminList: adminList, adminAdd: adminAdd, adminRename: adminRename, adminDelete: adminDelete
};

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var fn = ACTIONS[req.action];
    if (!fn) throw new Error('Неизвестное действие');
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------- работа с таблицей ----------

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
  }
  return s;
}

function rows_(name, head) {
  var values = sheet_(name, head).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < values.length; i++) {
    if (values[i][0] === '' || values[i][0] === null) continue;
    out.push({ row: i + 1, v: values[i] });
  }
  return out;
}

function newId_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 10);
}

function clean_(s, max) {
  return String(s == null ? '' : s).trim().slice(0, max);
}

// Достаёт из текста все ссылки, даже склеенные без пробела («https://a…https://b…»).
var URL_RE = /https?:\/\/.+?(?=https?:\/\/|[\s,;]|$)/gi;
function cleanLinks_(s) {
  var found = String(s == null ? '' : s).slice(0, 3000).match(URL_RE) || [];
  return found.map(function (u) { return u.replace(/[).,!?»"']+$/, '').slice(0, 500); })
    .filter(function (u) { return u.length > 10; }).slice(0, 5).join('\n');
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function person_(uid) {
  uid = clean_(uid, 40);
  if (!uid) throw new Error('Нужно войти');
  var ps = rows_(PEOPLE, P_HEAD);
  for (var i = 0; i < ps.length; i++) {
    if (String(ps[i].v[0]) === uid) return { id: uid, name: String(ps[i].v[1]) };
  }
  throw new Error('Участник не найден — войдите заново');
}

function findWish_(wid) {
  var ws = rows_(WISHES, W_HEAD);
  for (var i = 0; i < ws.length; i++) {
    if (String(ws[i].v[0]) === String(wid)) return ws[i];
  }
  return null;
}

function wish_(wid) {
  var ws = rows_(WISHES, W_HEAD);
  for (var i = 0; i < ws.length; i++) {
    if (String(ws[i].v[0]) === String(wid)) return ws[i];
  }
  throw new Error('Желание не найдено — обновите страницу');
}

// ---------- API для страницы ----------

function normName_(s) { return String(s).toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim(); }

// Список участников для экрана входа «Кто вы?».
function listPeople() {
  return rows_(PEOPLE, P_HEAD).map(function (r) { return { id: String(r.v[0]), name: String(r.v[1]), photo: String(r.v[4] || '') }; })
    .sort(function (a, b) { return a.name.localeCompare(b.name, 'ru'); });
}

// Если такое имя уже есть — входим в существующего участника, а не создаём нового.
function register(name) {
  name = clean_(name, 40);
  if (!name) throw new Error('Введите имя');
  return withLock_(function () {
    var ps = rows_(PEOPLE, P_HEAD);
    for (var i = 0; i < ps.length; i++) {
      if (normName_(ps[i].v[1]) === normName_(name)) return { id: String(ps[i].v[0]), name: String(ps[i].v[1]) };
    }
    var id = newId_();
    sheet_(PEOPLE, P_HEAD).appendRow([id, name, new Date()]);
    return { id: id, name: name };
  });
}

function getState(uid) {
  var me = person_(uid);
  var people = {}, avatars = {};
  rows_(PEOPLE, P_HEAD).forEach(function (r) {
    people[String(r.v[0])] = String(r.v[1]);
    if (r.v[4]) avatars[String(r.v[0])] = String(r.v[4]);
  });
  me.photo = avatars[me.id] || '';

  var cstat = commentStats_();
  var wishes = rows_(WISHES, W_HEAD).filter(function (r) {
    // Удалённое автором желание видит только тот, кто его взял.
    return !deleted_(r.v) || String(r.v[5] || '') === me.id;
  }).map(function (r) {
    var v = r.v;
    var owner = String(v[1]);
    var reservedBy = String(v[5] || '');
    var mine = owner === me.id && !deleted_(v);
    var w = {
      id: String(v[0]),
      owner: owner,
      ownerName: people[owner] || 'бывший участник',
      text: String(v[2]),
      link: String(v[3] || ''),
      note: String(v[4] || ''),
      photos: photos_(v),
      mine: mine
    };
    if (!mine) {
      // Только не-авторы узнают о брони.
      w.taken = !!reservedBy;
      w.byMe = reservedBy === me.id;
      if (w.byMe) w.done = v[6] === true || v[6] === 'TRUE';
      if (deleted_(v)) w.deleted = true;
    }
    return w;
  });

  wishes.forEach(function (w) {
    var c = cstat[w.id];
    w.cmt = c ? c.n : 0;
    if (c) {
      w.cmtAt = c.lastAt;
      w.cmtLastMine = c.lastAuthor === me.id;
      w.cmtWait = w.mine && c.lastAuthor !== me.id; // автору: последний вопрос ещё без ответа
    }
  });
  var dstat = dishCommentStats_();
  var dishes = rows_(DISHES, D_HEAD).map(function (r) {
    var o = String(r.v[1]);
    var id = String(r.v[0]), c = dstat[id];
    return { id: id, owner: o, ownerName: people[o] || 'бывший участник', title: String(r.v[2]),
             note: String(r.v[3] || ''), link: String(r.v[4] || ''), photo: String(r.v[5] || ''), mine: o === me.id,
             cmt: c ? c.n : 0, cmtAt: c ? c.lastAt : 0, cmtLastMine: c ? c.lastAuthor === me.id : false };
  });
  return { me: me, wishes: wishes, avatars: avatars, dishes: dishes,
           notifs: notifs_(me, wishes).concat(dishNotifs_(me, dishes, people)).sort(function (a, b) { return b.at - a.at; }).slice(0, 50) };
}

function addWish(uid, text, link, note, photos) {
  var me = person_(uid);
  text = clean_(text, 300);
  if (!text) throw new Error('Опишите желание');
  photos = (photos || []).slice(0, MAX_PHOTOS);
  // Фото загружаем до блокировки: это самая долгая часть.
  var ids = photos.map(function (p) { return savePhoto_(p.data, p.mime); });
  return withLock_(function () {
    headerPhotos_();
    sheet_(WISHES, W_HEAD).appendRow([newId_(), me.id, text, cleanLinks_(link), clean_(note, 500), '', false, new Date(), ids.join(',')]);
    return getState(uid);
  });
}

function editWish(uid, wid, text, link, note) {
  var me = person_(uid);
  text = clean_(text, 300);
  if (!text) throw new Error('Опишите желание');
  return withLock_(function () {
    var w = wish_(wid);
    if (String(w.v[1]) !== me.id) throw new Error('Менять можно только свои желания');
    sheet_(WISHES, W_HEAD).getRange(w.row, 3, 1, 3).setValues([[text, cleanLinks_(link), clean_(note, 500)]]);
    return getState(uid);
  });
}

function deleteWish(uid, wid) {
  var me = person_(uid);
  return withLock_(function () {
    var w = findWish_(wid);
    if (!w || deleted_(w.v)) return getState(uid); // уже удалено (повторное нажатие)
    if (String(w.v[1]) !== me.id) throw new Error('Удалять можно только свои желания');
    removeWishRow_(w);
    return getState(uid);
  });
}

function reserve(uid, wid) {
  var me = person_(uid);
  return withLock_(function () {
    var w = wish_(wid);
    if (String(w.v[1]) === me.id) throw new Error('Своё желание взять нельзя');
    if (deleted_(w.v)) throw new Error('Это желание удалено');
    if (String(w.v[5] || '') === me.id) return getState(uid); // уже ваше (повторное нажатие)
    if (String(w.v[5] || '')) throw new Error('Это желание уже кто-то взял');
    sheet_(WISHES, W_HEAD).getRange(w.row, 6).setValue(me.id);
    return getState(uid);
  });
}

function unreserve(uid, wid) {
  var me = person_(uid);
  return withLock_(function () {
    var w = findWish_(wid);
    if (!w || !String(w.v[5] || '')) return getState(uid); // уже снято (повторное нажатие)
    if (String(w.v[5] || '') !== me.id) throw new Error('Это не ваша бронь');
    if (deleted_(w.v)) {
      // «Убрать из списка» для удалённого автором желания — стираем окончательно.
      trashPhotos_(photos_(w.v));
      sheet_(WISHES, W_HEAD).deleteRow(w.row);
      purgeComments_(function (c) { return String(c[1]) === String(wid); });
    } else {
      sheet_(WISHES, W_HEAD).getRange(w.row, 6, 1, 2).setValues([['', false]]);
    }
    return getState(uid);
  });
}

function setDone(uid, wid, done) {
  var me = person_(uid);
  return withLock_(function () {
    var w = wish_(wid);
    if (String(w.v[5] || '') !== me.id) throw new Error('Это не ваша бронь');
    sheet_(WISHES, W_HEAD).getRange(w.row, 7).setValue(!!done);
    return getState(uid);
  });
}

// ---------- участники заранее (для организатора) ----------

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎁 Банк желаний')
    .addItem('Создать ссылки для новых участников', 'makeLinks')
    .addToUi();
}

/**
 * Впишите имена в столбец «имя» листа «Люди» (столбец id оставьте пустым)
 * и запустите меню «🎁 Банк желаний → Создать ссылки…».
 * Скрипт выдаст каждому id и запишет личную ссылку в последний столбец.
 */
function makeLinks() {
  var s = sheet_(PEOPLE, P_HEAD);
  if (s.getLastColumn() < P_HEAD.length) s.getRange(1, 1, 1, P_HEAD.length).setValues([P_HEAD]);
  var values = s.getDataRange().getValues();
  var made = 0;
  for (var i = 1; i < values.length; i++) {
    var id = String(values[i][0] || '');
    var name = clean_(values[i][1], 40);
    if (!name) continue;
    if (!id) {
      id = newId_();
      s.getRange(i + 1, 1).setValue(id);
      s.getRange(i + 1, 3).setValue(new Date());
      made++;
    }
    s.getRange(i + 1, 4).setValue(SITE_URL + '?u=' + id);
  }
  try { SpreadsheetApp.getUi().alert('Готово: новых участников — ' + made + '. Ссылки в столбце «личная ссылка».'); } catch (e) {}
}

// ---------- управление участниками (admin.html) ----------
// Организатор видит только людей и число их желаний — никаких броней.

function admin_(key) {
  var k = adminKey_();
  if (!k) throw new Error('Пароль организатора не задан: добавьте свойство скрипта ADMIN_KEY');
  if (String(key) !== k) throw new Error('Неверный пароль');
}

function adminList(key) {
  admin_(key);
  var counts = {};
  rows_(WISHES, W_HEAD).forEach(function (r) { if (deleted_(r.v)) return; var o = String(r.v[1]); counts[o] = (counts[o] || 0) + 1; });
  return rows_(PEOPLE, P_HEAD).map(function (r) {
    var id = String(r.v[0]);
    return { id: id, name: String(r.v[1]), wishes: counts[id] || 0 };
  });
}

function adminAdd(key, names) {
  admin_(key);
  return withLock_(function () {
    var s = sheet_(PEOPLE, P_HEAD);
    String(names || '').split(/[\n,;]+/).forEach(function (n) {
      n = clean_(n, 40);
      if (n) s.appendRow([newId_(), n, new Date()]);
    });
    return adminList(key);
  });
}

function adminRename(key, id, name) {
  admin_(key);
  name = clean_(name, 40);
  if (!name) throw new Error('Пустое имя');
  return withLock_(function () {
    var ps = rows_(PEOPLE, P_HEAD);
    for (var i = 0; i < ps.length; i++) {
      if (String(ps[i].v[0]) === String(id)) {
        sheet_(PEOPLE, P_HEAD).getRange(ps[i].row, 2).setValue(name);
        return adminList(key);
      }
    }
    throw new Error('Участник не найден');
  });
}

// Удаляет участника, его желания и снимает его брони с чужих желаний.
function adminDelete(key, id) {
  admin_(key);
  id = String(id);
  return withLock_(function () {
    var ws = sheet_(WISHES, W_HEAD);
    var wr = rows_(WISHES, W_HEAD);
    for (var i = wr.length - 1; i >= 0; i--) {
      if (String(wr[i].v[1]) === id) removeWishRow_(wr[i]);
      else if (String(wr[i].v[5] || '') === id) ws.getRange(wr[i].row, 6, 1, 2).setValues([['', false]]);
    }
    var ps = rows_(PEOPLE, P_HEAD);
    for (var j = ps.length - 1; j >= 0; j--) {
      if (String(ps[j].v[0]) === id) { trashPhotos_(ps[j].v[4] ? [String(ps[j].v[4])] : []); sheet_(PEOPLE, P_HEAD).deleteRow(ps[j].row); }
    }
    purgeComments_(function (c) { return String(c[2]) === id; });
    var ds = sheet_(DISHES, D_HEAD), dr = rows_(DISHES, D_HEAD);
    var goneDishes = {};
    for (var d = dr.length - 1; d >= 0; d--) if (String(dr[d].v[1]) === id) { goneDishes[String(dr[d].v[0])] = true; trashPhotos_(dr[d].v[5] ? [String(dr[d].v[5])] : []); ds.deleteRow(dr[d].row); }
    purgeDishComments_(function (c) { return goneDishes[String(c[1])] || String(c[2]) === id; });
    return adminList(key);
  });
}

// ---------- фото (хранятся на Google Диске владельца скрипта) ----------

var PHOTO_FOLDER = 'Банк желаний — фото';

function photos_(v) {
  return String(v[8] || '').split(',').filter(function (x) { return x; });
}

function headerPhotos_() {
  var s = sheet_(WISHES, W_HEAD);
  if (!s.getRange(1, 9).getValue()) s.getRange(1, 9).setValue('фото');
}

function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PHOTO_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(PHOTO_FOLDER);
  props.setProperty('PHOTO_FOLDER_ID', f.getId());
  return f;
}

function savePhoto_(data, mime) {
  mime = String(mime || 'image/jpeg');
  if (!/^image\/(jpeg|png|webp|gif)$/.test(mime)) throw new Error('Можно прикладывать только картинки');
  var bytes = Utilities.base64Decode(String(data || ''));
  if (bytes.length > 3 * 1024 * 1024) throw new Error('Фото слишком большое');
  var file = folder_().createFile(Utilities.newBlob(bytes, mime, 'photo-' + newId_()));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}

function trashPhotos_(ids) {
  ids.forEach(function (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} });
}

function addPhoto(uid, wid, data, mime) {
  var me = person_(uid);
  var w0 = wish_(wid);
  if (String(w0.v[1]) !== me.id) throw new Error('Фото можно добавлять только к своим желаниям');
  if (photos_(w0.v).length >= MAX_PHOTOS) throw new Error('Не больше ' + MAX_PHOTOS + ' фото');
  var fid = savePhoto_(data, mime);
  return withLock_(function () {
    var w = wish_(wid);
    headerPhotos_();
    sheet_(WISHES, W_HEAD).getRange(w.row, 9).setValue(photos_(w.v).concat([fid]).join(','));
    return getState(uid);
  });
}

function removePhoto(uid, wid, fid) {
  var me = person_(uid);
  return withLock_(function () {
    var w = wish_(wid);
    if (String(w.v[1]) !== me.id) throw new Error('Это не ваше желание');
    var ids = photos_(w.v);
    if (ids.indexOf(String(fid)) < 0) throw new Error('Фото не найдено');
    trashPhotos_([String(fid)]);
    sheet_(WISHES, W_HEAD).getRange(w.row, 9).setValue(ids.filter(function (x) { return x !== String(fid); }).join(','));
    return getState(uid);
  });
}

// ---------- удаление желаний ----------

function deleted_(v) { return v[9] === true || v[9] === 'TRUE'; }

// Если желание уже кто-то взял — не стираем, а помечаем «удалено»,
// чтобы у взявшего осталась пометка. Иначе удаляем совсем.
function removeWishRow_(w) {
  var s = sheet_(WISHES, W_HEAD);
  if (String(w.v[5] || '')) {
    if (!s.getRange(1, 10).getValue()) s.getRange(1, 9, 1, 2).setValues([['фото', 'удалено']]);
    s.getRange(w.row, 10).setValue(true);
  } else {
    trashPhotos_(photos_(w.v));
    s.deleteRow(w.row);
    purgeComments_(function (c) { return String(c[1]) === String(w.v[0]); });
  }
}

// ---------- вопросы к желаниям ----------
// Анонимны: никто, кроме самого спросившего, не узнаёт, кто задал вопрос.
// Ответы автора желания подписаны его именем.

var COMMENTS = 'Комментарии';
var C_HEAD = ['id', 'желание', 'кто', 'текст', 'дата', 'изменено', 'ответ на'];

function commentStats_() {
  var out = {};
  rows_(COMMENTS, C_HEAD).forEach(function (r) {
    var wid = String(r.v[1]);
    var at = new Date(r.v[4]).getTime() || 0;
    var o = out[wid] = out[wid] || { n: 0, lastAt: 0, lastAuthor: '' };
    o.n++;
    if (at >= o.lastAt) { o.lastAt = at; o.lastAuthor = String(r.v[2]); }
  });
  return out;
}

function purgeComments_(match) {
  var s = sheet_(COMMENTS, C_HEAD);
  var cs = rows_(COMMENTS, C_HEAD);
  for (var i = cs.length - 1; i >= 0; i--) if (match(cs[i].v)) s.deleteRow(cs[i].row);
}

// Желание, которое этот участник может обсуждать: видимое ему.
function visibleWish_(me, wid) {
  var w = findWish_(wid);
  if (!w || (deleted_(w.v) && String(w.v[5] || '') !== me.id)) throw new Error('Желание не найдено — обновите страницу');
  return w;
}

function listComments(uid, wid) {
  var me = person_(uid);
  var w = visibleWish_(me, wid);
  var owner = String(w.v[1]);
  return rows_(COMMENTS, C_HEAD).filter(function (r) { return String(r.v[1]) === String(wid); })
    .map(function (r) {
      var who = String(r.v[2]);
      return {
        id: String(r.v[0]),
        text: String(r.v[3]),
        at: new Date(r.v[4]).getTime() || 0,
        edited: !!r.v[5],
        replyTo: String(r.v[6] || ''),
        mine: who === me.id,
        byOwner: who === owner
      };
    })
    .sort(function (a, b) { return a.at - b.at; });
}

function addComment(uid, wid, text, replyTo) {
  var me = person_(uid);
  text = clean_(text, 1000);
  if (!text) throw new Error('Напишите сообщение');
  return withLock_(function () {
    var w = visibleWish_(me, wid);
    if (deleted_(w.v)) throw new Error('Желание удалено автором');
    var cs = sheet_(COMMENTS, C_HEAD);
    if (cs.getRange(1, 7).getValue() !== 'ответ на') cs.getRange(1, 1, 1, C_HEAD.length).setValues([C_HEAD]);
    // отвечать можно только на сообщение из этого же обсуждения
    replyTo = String(replyTo || '');
    if (replyTo && !rows_(COMMENTS, C_HEAD).some(function (r) { return String(r.v[0]) === replyTo && String(r.v[1]) === String(wid); })) replyTo = '';
    cs.appendRow([newId_(), String(wid), me.id, text, new Date(), '', replyTo]);
    return listComments(uid, wid);
  });
}

function deleteComment(uid, cid) {
  var me = person_(uid);
  return withLock_(function () {
    var cs = rows_(COMMENTS, C_HEAD);
    for (var i = 0; i < cs.length; i++) {
      if (String(cs[i].v[0]) === String(cid)) {
        if (String(cs[i].v[2]) !== me.id) throw new Error('Удалять можно только свои сообщения');
        var wid = String(cs[i].v[1]);
        sheet_(COMMENTS, C_HEAD).deleteRow(cs[i].row);
        return listComments(uid, wid);
      }
    }
    throw new Error('Сообщение не найдено');
  });
}

function editComment(uid, cid, text) {
  var me = person_(uid);
  text = clean_(text, 1000);
  if (!text) throw new Error('Пустое сообщение');
  return withLock_(function () {
    var cs = rows_(COMMENTS, C_HEAD);
    for (var i = 0; i < cs.length; i++) {
      if (String(cs[i].v[0]) === String(cid)) {
        if (String(cs[i].v[2]) !== me.id) throw new Error('Менять можно только свои сообщения');
        var s = sheet_(COMMENTS, C_HEAD);
        if (!s.getRange(1, 6).getValue()) s.getRange(1, 6).setValue('изменено');
        s.getRange(cs[i].row, 4).setValue(text);
        s.getRange(cs[i].row, 6).setValue(new Date());
        return listComments(uid, String(cs[i].v[1]));
      }
    }
    throw new Error('Сообщение не найдено');
  });
}

// ---------- профиль ----------

function personRow_(uid) {
  var ps = rows_(PEOPLE, P_HEAD);
  for (var i = 0; i < ps.length; i++) if (String(ps[i].v[0]) === String(uid)) return ps[i];
  throw new Error('Участник не найден — войдите заново');
}

function headerAvatar_() {
  var s = sheet_(PEOPLE, P_HEAD);
  if (!s.getRange(1, 5).getValue()) s.getRange(1, 1, 1, P_HEAD.length).setValues([P_HEAD]);
}

function updateProfile(uid, name) {
  person_(uid);
  name = clean_(name, 40);
  if (!name) throw new Error('Введите имя');
  return withLock_(function () {
    var ps = rows_(PEOPLE, P_HEAD), row = null;
    for (var i = 0; i < ps.length; i++) {
      if (String(ps[i].v[0]) === String(uid)) row = ps[i];
      else if (normName_(ps[i].v[1]) === normName_(name)) throw new Error('Такое имя уже есть у другого участника');
    }
    sheet_(PEOPLE, P_HEAD).getRange(row.row, 2).setValue(name);
    return getState(uid);
  });
}

function setAvatar(uid, data, mime) {
  person_(uid);
  var fid = savePhoto_(data, mime); // загрузка до блокировки
  return withLock_(function () {
    headerAvatar_();
    var r = personRow_(uid);
    if (r.v[4]) trashPhotos_([String(r.v[4])]);
    sheet_(PEOPLE, P_HEAD).getRange(r.row, 5).setValue(fid);
    return getState(uid);
  });
}

function removeAvatar(uid) {
  person_(uid);
  return withLock_(function () {
    var r = personRow_(uid);
    if (r.v[4]) {
      trashPhotos_([String(r.v[4])]);
      sheet_(PEOPLE, P_HEAD).getRange(r.row, 5).setValue('');
    }
    return getState(uid);
  });
}

// ---------- уведомления (колокольчик) ----------
// Для участника: вопросы к его желаниям, ответы автора в обсуждениях, где он писал,
// и ответы на его сообщения. Кто задал вопрос — не раскрывается.
function notifs_(me, wishes) {
  var byWish = {};
  wishes.forEach(function (w) { byWish[w.id] = w; });
  var rows = rows_(COMMENTS, C_HEAD).map(function (r) {
    return { id: String(r.v[0]), wid: String(r.v[1]), who: String(r.v[2]), text: String(r.v[3]),
             at: new Date(r.v[4]).getTime() || 0, replyTo: String(r.v[6] || '') };
  });
  var mineIds = {}, wroteIn = {};
  rows.forEach(function (c) { if (c.who === me.id) { mineIds[c.id] = true; wroteIn[c.wid] = true; } });
  var out = [];
  rows.forEach(function (c) {
    var w = byWish[c.wid];
    if (!w || c.who === me.id) return;
    var fromOwner = c.who === w.owner;
    var kind = '';
    if (w.mine) kind = 'question';
    else if (fromOwner && (wroteIn[c.wid] || mineIds[c.replyTo])) kind = 'answer';
    else if (mineIds[c.replyTo]) kind = 'reply';
    if (!kind) return;
    out.push({ id: c.id, wid: c.wid, wish: w.text, kind: kind, from: fromOwner ? w.ownerName : '', text: c.text.slice(0, 140), at: c.at });
  });
  out.sort(function (a, b) { return b.at - a.at; });
  return out.slice(0, 40);
}

// ---------- новогодний стол ----------
// Блюда видят все. Менять и удалять можно только свои.

var DISHES = 'Блюда';
var D_HEAD = ['id', 'кто', 'блюдо', 'комментарий', 'ссылка', 'фото', 'дата'];

function myDish_(me, did) {
  var ds = rows_(DISHES, D_HEAD);
  for (var i = 0; i < ds.length; i++) {
    if (String(ds[i].v[0]) === String(did)) {
      if (String(ds[i].v[1]) !== me.id) throw new Error('Менять можно только свои блюда');
      return ds[i];
    }
  }
  return null;
}

function addDish(uid, title, note, link, photo) {
  var me = person_(uid);
  title = clean_(title, 200);
  if (!title) throw new Error('Напишите, что за блюдо');
  var fid = photo && photo.data ? savePhoto_(photo.data, photo.mime) : '';
  return withLock_(function () {
    sheet_(DISHES, D_HEAD).appendRow([newId_(), me.id, title, clean_(note, 500), cleanLinks_(link), fid, new Date()]);
    return getState(uid);
  });
}

function editDish(uid, did, title, note, link) {
  var me = person_(uid);
  title = clean_(title, 200);
  if (!title) throw new Error('Напишите, что за блюдо');
  return withLock_(function () {
    var d = myDish_(me, did);
    if (!d) throw new Error('Блюдо не найдено — обновите страницу');
    sheet_(DISHES, D_HEAD).getRange(d.row, 3, 1, 3).setValues([[title, clean_(note, 500), cleanLinks_(link)]]);
    return getState(uid);
  });
}

function deleteDish(uid, did) {
  var me = person_(uid);
  return withLock_(function () {
    var d = myDish_(me, did);
    if (!d) return getState(uid); // уже удалено (повторное нажатие)
    if (d.v[5]) trashPhotos_([String(d.v[5])]);
    sheet_(DISHES, D_HEAD).deleteRow(d.row);
    purgeDishComments_(function (c) { return String(c[1]) === String(did); });
    return getState(uid);
  });
}

function setDishPhoto(uid, did, data, mime) {
  var me = person_(uid);
  if (!myDish_(me, did)) throw new Error('Блюдо не найдено — обновите страницу');
  var fid = savePhoto_(data, mime);
  return withLock_(function () {
    var d = myDish_(me, did);
    if (d.v[5]) trashPhotos_([String(d.v[5])]);
    sheet_(DISHES, D_HEAD).getRange(d.row, 6).setValue(fid);
    return getState(uid);
  });
}

function removeDishPhoto(uid, did) {
  var me = person_(uid);
  return withLock_(function () {
    var d = myDish_(me, did);
    if (d && d.v[5]) { trashPhotos_([String(d.v[5])]); sheet_(DISHES, D_HEAD).getRange(d.row, 6).setValue(''); }
    return getState(uid);
  });
}

// ---------- обсуждение блюд (не анонимное) ----------

var DCOMMENTS = 'Обсуждение блюд';
var DC_HEAD = ['id', 'блюдо', 'кто', 'текст', 'дата', 'изменено', 'ответ на'];

function dishCommentStats_() {
  var out = {};
  rows_(DCOMMENTS, DC_HEAD).forEach(function (r) {
    var did = String(r.v[1]), at = new Date(r.v[4]).getTime() || 0;
    var o = out[did] = out[did] || { n: 0, lastAt: 0, lastAuthor: '' };
    o.n++;
    if (at >= o.lastAt) { o.lastAt = at; o.lastAuthor = String(r.v[2]); }
  });
  return out;
}

function purgeDishComments_(match) {
  var s = sheet_(DCOMMENTS, DC_HEAD), cs = rows_(DCOMMENTS, DC_HEAD);
  for (var i = cs.length - 1; i >= 0; i--) if (match(cs[i].v)) s.deleteRow(cs[i].row);
}

function dishById_(did) {
  var ds = rows_(DISHES, D_HEAD);
  for (var i = 0; i < ds.length; i++) if (String(ds[i].v[0]) === String(did)) return ds[i];
  throw new Error('Блюдо не найдено — обновите страницу');
}

function listDishComments(uid, did) {
  var me = person_(uid);
  var owner = String(dishById_(did).v[1]);
  var names = {};
  rows_(PEOPLE, P_HEAD).forEach(function (r) { names[String(r.v[0])] = String(r.v[1]); });
  return rows_(DCOMMENTS, DC_HEAD).filter(function (r) { return String(r.v[1]) === String(did); })
    .map(function (r) {
      var who = String(r.v[2]);
      return { id: String(r.v[0]), text: String(r.v[3]), at: new Date(r.v[4]).getTime() || 0, edited: !!r.v[5],
               replyTo: String(r.v[6] || ''), mine: who === me.id, byOwner: who === owner,
               who: who, name: names[who] || 'бывший участник' };
    })
    .sort(function (a, b) { return a.at - b.at; });
}

function addDishComment(uid, did, text, replyTo) {
  var me = person_(uid);
  text = clean_(text, 1000);
  if (!text) throw new Error('Напишите сообщение');
  return withLock_(function () {
    dishById_(did);
    replyTo = String(replyTo || '');
    if (replyTo && !rows_(DCOMMENTS, DC_HEAD).some(function (r) { return String(r.v[0]) === replyTo && String(r.v[1]) === String(did); })) replyTo = '';
    sheet_(DCOMMENTS, DC_HEAD).appendRow([newId_(), String(did), me.id, text, new Date(), '', replyTo]);
    return listDishComments(uid, did);
  });
}

function myDishComment_(me, cid) {
  var cs = rows_(DCOMMENTS, DC_HEAD);
  for (var i = 0; i < cs.length; i++) {
    if (String(cs[i].v[0]) === String(cid)) {
      if (String(cs[i].v[2]) !== me.id) throw new Error('Можно менять только свои сообщения');
      return cs[i];
    }
  }
  throw new Error('Сообщение не найдено');
}

function editDishComment(uid, cid, text) {
  var me = person_(uid);
  text = clean_(text, 1000);
  if (!text) throw new Error('Пустое сообщение');
  return withLock_(function () {
    var c = myDishComment_(me, cid);
    var s = sheet_(DCOMMENTS, DC_HEAD);
    s.getRange(c.row, 4).setValue(text);
    s.getRange(c.row, 6).setValue(new Date());
    return listDishComments(uid, String(c.v[1]));
  });
}

function deleteDishComment(uid, cid) {
  var me = person_(uid);
  return withLock_(function () {
    var c = myDishComment_(me, cid);
    sheet_(DCOMMENTS, DC_HEAD).deleteRow(c.row);
    return listDishComments(uid, String(c.v[1]));
  });
}

// Уведомления по блюдам: автору — все сообщения к его блюду; остальным — новые сообщения
// в обсуждениях, где они писали, и ответы на их сообщения.
function dishNotifs_(me, dishes, names) {
  var byDish = {};
  dishes.forEach(function (d) { byDish[d.id] = d; });
  var rows = rows_(DCOMMENTS, DC_HEAD).map(function (r) {
    return { id: String(r.v[0]), did: String(r.v[1]), who: String(r.v[2]), text: String(r.v[3]),
             at: new Date(r.v[4]).getTime() || 0, replyTo: String(r.v[6] || '') };
  });
  var mineIds = {}, wroteIn = {};
  rows.forEach(function (c) { if (c.who === me.id) { mineIds[c.id] = true; wroteIn[c.did] = true; } });
  var out = [];
  rows.forEach(function (c) {
    var d = byDish[c.did];
    if (!d || c.who === me.id) return;
    if (!(d.mine || wroteIn[c.did] || mineIds[c.replyTo])) return;
    out.push({ id: c.id, wid: c.did, dish: true, wish: d.title, kind: d.mine ? 'dishmine' : 'dish',
               from: names[c.who] || 'Кто-то', text: c.text.slice(0, 140), at: c.at });
  });
  return out;
}
