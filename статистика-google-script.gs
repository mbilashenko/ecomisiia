/* =====================================================================
   Збір результатів гри «Екомісія» у Google Таблицю
   ---------------------------------------------------------------------
   ЯК ПІДКЛЮЧИТИ (один раз, ~5 хвилин):

   1. Створіть нову Google Таблицю (sheets.new), назвіть, напр., «Екомісія — результати».
   2. Меню «Розширення» → «Apps Script».
   3. Видаліть усе у вікні коду й вставте цей файл повністю. Натисніть 💾 «Зберегти».
   4. Кнопка «Розгорнути» (Deploy) → «Нове розгортання» (New deployment).
        • Тип (⚙️): «Веб-застосунок» (Web app)
        • Виконувати як: «Я» (Me)
        • Хто має доступ: «Усі» (Anyone)
      → «Розгорнути». Google попросить дозвіл — «Надати доступ»
        (якщо з'явиться «Додаток не перевірено»: «Додатково» → «Перейти до …»).
   5. Скопіюйте «URL веб-застосунку» (закінчується на /exec)
      і вставте його у файл config.js:  STATS_URL: "https://script.google.com/…/exec",
   6. Завантажте оновлений config.js на сайт гри.

   Перевірка: відкрийте URL /exec у браузері — має з'явитися «Екомісія: статистика працює ✅».

   Якщо змінюєте цей код пізніше: «Розгорнути» → «Керувати розгортаннями» → ✏️ →
   Версія: «Нова версія» → «Розгорнути» (адреса залишиться та сама).
   ===================================================================== */

const SHEET_NAME = "Результати";
const HEADERS = [
  "Дата і час", "Ім'я", "Клас", "Правильно", "З предметів", "Шкала (з 18)", "Звання",
  "Хвиль пройдено", "Остання хвиля", "Життів лишилось", "Пройшов гру", "Час (с)", "Помилки",
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet_();
    sh.appendRow([
      new Date(),
      clean_(d.name, 40), clean_(d.cls, 10),
      num_(d.score), num_(d.total), num_(d.scale18), clean_(d.rank, 40),
      `${num_(d.wavesDone)} з ${num_(d.wavesTotal)}`, clean_(d.reachedWave, 30),
      num_(d.lives), d.finished ? "так" : "ні", num_(d.seconds),
      clean_(d.mistakes, 1500),
    ]);
    return ContentService.createTextOutput("ok");
  } catch (err) {
    return ContentService.createTextOutput("error: " + err);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput("Екомісія: статистика працює ✅");
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#d9f2e3");
    sh.setFrozenRows(1);
  }
  return sh;
}

// Обрізає довжину й не дає вставити формулу (захист таблиці)
function clean_(v, max) {
  let s = String(v == null ? "" : v).slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v) {
  const n = Number(v);
  return isFinite(n) ? n : "";
}
