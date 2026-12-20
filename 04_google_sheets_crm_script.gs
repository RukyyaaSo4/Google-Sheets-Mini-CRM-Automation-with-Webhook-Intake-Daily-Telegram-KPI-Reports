/**
 * Google Sheets Mini-CRM + Telegram Automation (Google Apps Script)
 * Функціонал:
 * 1. Прийом нових заявок із сайту або бота через Web App Webhook (doPost)
 * 2. Миттєве сповіщення в Telegram при зміні статусу угоди на "Оплачено" або "Терміново"
 * 3. Автоматичний щоденний KPI-звіт керівнику в Telegram (наприклад, о 09:00)
 * 4. Власне меню у Google Таблиці для швидкої ініціалізації та тестування
 */

const CONFIG = {
  SHEET_NAME: "Leads",
  TELEGRAM_BOT_TOKEN: "REPLACE_WITH_BOT_TOKEN",
  TELEGRAM_CHAT_ID: "REPLACE_WITH_CHAT_ID",
  STATUS_COL: 6, // Колонка F: Статус
  AMOUNT_COL: 5  // Колонка E: Сума (грн)
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("⚡ CRM Автоматизація")
    .addItem("1. Створити шаблон таблиці", "setupCrmTemplate")
    .addItem("2. Надіслати тестовий звіт у Telegram", "sendDailyTelegramDigest")
    .addToUi();
}

/**
 * Створює структуру аркуша Leads із валідацією статусів та умовним форматуванням
 */
function setupCrmTemplate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }

  const headers = ["Дата", "Клієнт", "Контакт", "Послуга", "Сума (грн)", "Статус", "Джерело", "Нотатка"];
  sheet.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight("bold")
    .setBackground("#0f766e")
    .setFontColor("#ffffff");

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Новий", "В роботі", "Очікує оплату", "Оплачено", "Терміново", "Відмова"], true)
    .build();
  sheet.getRange("F2:F500").setDataValidation(statusRule);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

/**
 * Webhook-ендпоінт: приймає POST JSON-заявки із сайту, n8n або Telegram-бота
 */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || "{}");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.getActiveSheet();

    const now = Utilities.formatDate(new Date(), "Europe/Kyiv", "yyyy-MM-dd HH:mm");
    const row = [
      now,
      data.name || "Без імені",
      data.contact || data.phone || "Не вказано",
      data.service || "Запит",
      Number(data.amount) || 0,
      "Новий",
      data.source || "Website",
      data.note || ""
    ];
    sheet.appendRow(row);

    sendTelegramMessage(
      `📥 *Новий лід у Google Sheets CRM*\n` +
      `👤 Клієнт: ${row[1]}\n` +
      `📞 Контакт: ${row[2]}\n` +
      `🛠 Послуга: ${row[3]}\n` +
      `💰 Оцінка: ${row[4]} грн`
    );

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Спрацьовує при ручній зміні статусу в таблиці (потрібно встановити Installable Trigger -> On edit)
 */
function handleStatusChange(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.SHEET_NAME) return;
  if (e.range.getColumn() !== CONFIG.STATUS_COL || e.range.getRow() < 2) return;

  const newStatus = e.value;
  if (newStatus !== "Оплачено" && newStatus !== "Терміново") return;

  const rowValues = sheet.getRange(e.range.getRow(), 1, 1, 8).getValues()[0];
  const emoji = newStatus === "Оплачено" ? "✅" : "🚨";

  sendTelegramMessage(
    `${emoji} *Оновлення статусу угоди: ${newStatus}*\n` +
    `👤 Клієнт: ${rowValues[1]}\n` +
    `🛠 Послуга: ${rowValues[3]}\n` +
    `💰 Сума: ${rowValues[4]} грн`
  );
}

/**
 * Щоденний KPI-дайджест керівнику в Telegram (прив'язується до Time-driven тригера на 09:00)
 */
function sendDailyTelegramDigest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) return;

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return;

  let totalLeads = 0;
  let newCount = 0;
  let inProgress = 0;
  let wonCount = 0;
  let wonRevenue = 0;
  let pipelineValue = 0;

  for (let i = 1; i < data.length; i++) {
    const amount = Number(data[i][CONFIG.AMOUNT_COL - 1]) || 0;
    const status = String(data[i][CONFIG.STATUS_COL - 1] || "").trim();
    if (!data[i][1]) continue;

    totalLeads++;
    if (status === "Новий") { newCount++; pipelineValue += amount; }
    else if (status === "В роботі" || status === "Очікує оплату") { inProgress++; pipelineValue += amount; }
    else if (status === "Оплачено") { wonCount++; wonRevenue += amount; }
  }

  const conversion = totalLeads > 0 ? ((wonCount / totalLeads) * 100).toFixed(1) : "0.0";
  const msg =
    `📊 *Щоденний CRM-звіт (Google Sheets)*\n\n` +
    `• Всього лідів у базі: *${totalLeads}*\n` +
    `• Нових (потребують уваги): *${newCount}*\n` +
    `• В роботі: *${inProgress}*\n` +
    `• Закрито в оплату: *${wonCount}* (${conversion}%)\n\n` +
    `💰 Оплачена виручка: *${wonRevenue.toLocaleString("uk-UA")} грн*\n` +
    `📈 В активній воронці: *${pipelineValue.toLocaleString("uk-UA")} грн*`;

  sendTelegramMessage(msg);
}

function sendTelegramMessage(text) {
  if (!CONFIG.TELEGRAM_BOT_TOKEN || CONFIG.TELEGRAM_BOT_TOKEN.startsWith("REPLACE")) {
    Logger.log("Telegram message (demo): " + text);
    return;
  }
  const url = `https://api.telegram.org/bot${CONFIG.TELEGRAM_BOT_TOKEN}/sendMessage`;
  UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      chat_id: CONFIG.TELEGRAM_CHAT_ID,
      text: text,
      parse_mode: "Markdown"
    }),
    muteHttpExceptions: true
  });
}
