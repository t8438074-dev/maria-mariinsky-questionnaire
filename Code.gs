/**
 * Бесплатный приёмник ответов анкеты Марии Волковой.
 * Хранилище: закрытая папка Google Drive + Google Sheets.
 */

const MAX_FILE_BYTES = 8 * 1024 * 1024;

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("FOLDER_ID") || props.getProperty("SHEET_ID")) {
    throw new Error("Ресурсы уже созданы. Не запускайте setup() повторно.");
  }

  const folder = DriveApp.createFolder("Анкета Марии Волковой — ответы");
  const spreadsheet = SpreadsheetApp.create("Анкета Марии Волковой — ответы");
  const sheet = spreadsheet.getActiveSheet();
  sheet.setName("Ответы");
  sheet.appendRow([
    "Дата и время", "ID отправки", "Имя", "Тип",
    "Вопрос", "Имя файла", "Ссылка на файл", "Текстовый ответ"
  ]);
  sheet.setFrozenRows(1);

  const accessCode = Utilities.getUuid().replace(/-/g, "").substring(0, 10).toUpperCase();
  props.setProperties({
    FOLDER_ID: folder.getId(),
    SHEET_ID: spreadsheet.getId(),
    ACCESS_CODE: accessCode
  });

  Logger.log("НАСТРОЙКА ЗАВЕРШЕНА");
  Logger.log("Код доступа для Марии: " + accessCode);
  Logger.log("Папка с аудио и фото: " + folder.getUrl());
  Logger.log("Таблица ответов: " + spreadsheet.getUrl());
}

function doPost(e) {
  let payload;
  let requestId = "";

  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error("Пустой запрос.");
    payload = JSON.parse(e.postData.contents);
    requestId = String(payload.requestId || "");

    const props = PropertiesService.getScriptProperties();
    const expectedCode = props.getProperty("ACCESS_CODE");
    if (!expectedCode || String(payload.accessCode || "") !== expectedCode) {
      throw new Error("Неверный код доступа.");
    }

    const name = cleanText_(payload.name || "Мария Волкова", 120);
    const type = String(payload.type || "");
    const folder = DriveApp.getFolderById(props.getProperty("FOLDER_ID"));
    const sheet = SpreadsheetApp.openById(props.getProperty("SHEET_ID")).getSheetByName("Ответы");

    let fileName = "";
    let fileUrl = "";
    let text = "";

    if (type === "audio" || type === "photo") {
      const base64 = String(payload.base64 || "");
      if (!base64) throw new Error("Файл пустой.");
      if (base64.length > Math.ceil(MAX_FILE_BYTES * 4 / 3) + 100) {
        throw new Error("Файл больше 8 МБ. Запишите более короткий ответ.");
      }

      const mimeType = String(payload.mimeType || "");
      const allowed = type === "audio"
        ? ["audio/webm", "audio/mp4", "audio/ogg", "audio/aac", "audio/mpeg"]
        : ["image/jpeg", "image/png", "image/webp"];
      if (allowed.indexOf(mimeType) === -1) throw new Error("Недопустимый формат файла: " + mimeType);

      const bytes = Utilities.base64Decode(base64);
      if (bytes.length > MAX_FILE_BYTES) throw new Error("Файл больше 8 МБ.");
      fileName = safeFileName_(payload.fileName || (type + "_" + requestId));
      const file = folder.createFile(Utilities.newBlob(bytes, mimeType, fileName));
      fileName = file.getName();
      fileUrl = file.getUrl();
      text = cleanText_(payload.question || "", 500);
    } else if (type === "text") {
      text = String(payload.textContent || "");
      if (text.length > 45000) throw new Error("Текстовый ответ слишком большой.");
    } else {
      throw new Error("Неизвестный тип отправки.");
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      sheet.appendRow([
        new Date(), requestId, name, type,
        cleanText_(payload.question || (type === "text" ? "Все текстовые ответы" : ""), 500),
        fileName, fileUrl, text
      ]);
    } finally {
      lock.releaseLock();
    }

    return ContentService.createTextOutput("OK");
  } catch (error) {
    try {
      const props = PropertiesService.getScriptProperties();
      const sheetId = props.getProperty("SHEET_ID");
      if (sheetId && requestId) {
        const sheet = SpreadsheetApp.openById(sheetId).getSheetByName("Ответы");
        sheet.appendRow([new Date(), requestId, "", "error", "", "", "", String(error.message || error)]);
      }
    } catch (ignored) {}
    return ContentService.createTextOutput("ERROR: " + String(error.message || error));
  }
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const callback = String(params.callback || "");
  const job = String(params.job || "");
  const accessCode = String(params.accessCode || "");
  let result = { status: "pending" };

  try {
    const props = PropertiesService.getScriptProperties();
    if (accessCode !== props.getProperty("ACCESS_CODE")) {
      result = { status: "error", message: "Неверный код доступа." };
    } else if (job) {
      const sheet = SpreadsheetApp.openById(props.getProperty("SHEET_ID")).getSheetByName("Ответы");
      const values = sheet.getDataRange().getValues();
      for (let i = values.length - 1; i >= 1; i--) {
        if (String(values[i][1]) === job) {
          result = String(values[i][3]) === "error"
            ? { status: "error", message: String(values[i][7] || "Не удалось сохранить ответ.") }
            : { status: "saved", fileUrl: String(values[i][6] || "") };
          break;
        }
      }
    }
  } catch (error) {
    result = { status: "error", message: String(error.message || error) };
  }

  const json = JSON.stringify(result);
  if (/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function cleanText_(value, maxLength) {
  return String(value == null ? "" : value)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .substring(0, maxLength);
}

function safeFileName_(value) {
  return String(value || "file")
    .replace(/[\\/:*?"<>|\u0000-\u001F]/g, "_")
    .substring(0, 140);
}
