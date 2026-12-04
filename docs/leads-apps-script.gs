/**
 * Приём заявок с сайта BIBA BROWS в Google Таблицу + письмо мастеру.
 *
 * Как подключить (один раз):
 * 1. Создайте Google Таблицу (sheets.new), назовите «Заявки BIBA BROWS».
 * 2. В таблице: Расширения → Apps Script. Удалите всё и вставьте этот файл.
 * 3. Впишите свою почту в NOTIFY_EMAIL ниже (или оставьте пустой, если письма не нужны).
 * 4. Развернуть → Новое развёртывание → тип «Веб-приложение».
 *    Выполнять от имени: «Я». Доступ: «Все». Нажмите «Развернуть», разрешите доступ.
 * 5. Скопируйте «URL веб-приложения» (https://script.google.com/macros/s/.../exec)
 *    и пришлите его — он вставляется в поле leadUrl в index.html.
 */
const NOTIFY_EMAIL = "";   // например "master@gmail.com"
const SHEET_NAME = "Заявки";

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false }); }
  if (d.website) return out({ ok: true });            // ловушка для ботов
  if (!d.name || !d.phone) return out({ ok: false });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(["Получено", "Имя", "Телефон", "Услуга", "Дата", "Время", "Комментарий", "Язык"]);
  }
  sh.appendRow([new Date(), d.name, d.phone, d.service || "", d.date || "", d.time || "", d.note || "", d.lang || ""]);

  if (NOTIFY_EMAIL) {
    MailApp.sendEmail(NOTIFY_EMAIL, "Новая заявка с сайта: " + d.name,
      ["Имя: " + d.name, "Телефон: " + d.phone, "Услуга: " + (d.service || "—"),
       "Дата: " + (d.date || "—"), "Время: " + (d.time || "—"), "Комментарий: " + (d.note || "—")].join("\n"));
  }
  return out({ ok: true });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
