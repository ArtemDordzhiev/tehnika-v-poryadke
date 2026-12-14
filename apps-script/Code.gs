// Приём заявок с сайта в Google Таблицу.
// Лист должен называться «Заявки». Первая строка: Дата | Имя | Телефон | Тип техники | Район | Описание
const SHEET = 'Заявки';
const NOTIFY_EMAIL = ''; // впишите e-mail для уведомлений или оставьте пустым

function doPost(e) {
  const p = e.parameter || {};
  if (p.website) return ContentService.createTextOutput('ok'); // ловушка для ботов
  const phone = String(p.phone || '').replace(/\D/g, '');
  if (!p.name || phone.length < 10) return ContentService.createTextOutput('invalid');
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.getSheets()[0]; // если листа «Заявки» нет, берём первый
  const clean = v => String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&"); // защита от формул
  sh.appendRow([new Date(), clean(p.name), clean(p.phone), clean(p.type), clean(p.district), clean(p.desc)]);
  if (NOTIFY_EMAIL) {
    MailApp.sendEmail(NOTIFY_EMAIL, 'Новая заявка с сайта',
      `${p.name}\n${p.phone}\n${p.type}, ${p.district}\n${p.desc || ''}`);
  }
  return ContentService.createTextOutput('ok');
}
