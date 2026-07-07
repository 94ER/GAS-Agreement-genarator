const DEVICE_SPREADSHEET_ID = "1aoI3Lm1fx3VldwMNwPpuL74cUSXT8KBBDAm2ylXcA4Q";
const DEVICE_SHEET_NAME = "設備清單";
const OUTPUT_FOLDER_NAME = "生成的合约_PDF";
const DEFAULT_STANDARD_TEMPLATE_ID = "";
const DEFAULT_INSURANCE_TEMPLATE_ID = "";

const INSURANCE_MODEL_KEYWORDS = [
  "Pocket 4 P",
  "Pocket 4",
  "Pocket 3",
  "Action 6",
  "Action 5",
  "Action 4",
  "Osmo360",
  "Insta360 X5",
  "Insta360 X4",
  "Insta360 Ace Pro 2",
  "Insta360 Go 3s",
  "Dji neo 2",
  "Dji neo",
  "Dji flip",
  "Dji mini4pro",
  "Dji air3s",
  "Dji mini5pro",
  "Insta360 Luna ultra Black",
];

const NORMALIZED_INSURANCE_MODEL_KEYWORDS = INSURANCE_MODEL_KEYWORDS
  .map(function (model) {
    return normalizeLookupKey(model);
  })
  .filter(function (model) {
    return !!model;
  })
  .sort(function (a, b) {
    return b.length - a.length;
  });

const DEVICE_MAP_CACHE_KEY = "device_code_sn_map_v1";
const DEVICE_MAP_CACHE_TTL_SECONDS = 21600;
const OUTPUT_FOLDER_ID_PROPERTY = "OUTPUT_FOLDER_ID";

function doPost(e) {
  let requestData;

  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    requestData = payload.orderData || payload;
  } catch (error) {
    return responseJSON({ success: false, error: "JSON parsing failed: " + error.toString() });
  }

  const deviceName = requestData.deviceName || "";
  const rentalDays = getRentalDays(requestData.startDate, requestData.endDate);
  const useInsuranceTemplate = shouldUseInsuranceTemplate(deviceName);
  const templateId = resolveTemplateId(requestData, useInsuranceTemplate);

  if (!templateId) {
    return responseJSON({
      success: false,
      error: "Missing template ID. Provide templateIdFromRetool, or configure standard/insurance template IDs.",
    });
  }

  try {
    const foundSN = findDeviceSN(requestData.deviceCode);
    const rentalDateRange = formatRentalDateRange(requestData.startDate, requestData.endDate);
    const insuranceText = resolveInsuranceText(requestData, useInsuranceTemplate, rentalDays);
    const accessoriesListForDoc = parseAccessoriesList(requestData.accessories_list);
    const targetFolder = getOrCreateOutputFolder(OUTPUT_FOLDER_NAME);
    const templateFile = DriveApp.getFileById(templateId);
    const newFileName = `${requestData.customerName || "NoName"}_${requestData.orderId || "NoOrderId"}_Agreement`;
    const newFile = templateFile.makeCopy(newFileName, targetFolder);
    const doc = DocumentApp.openById(newFile.getId());
    const bodyContent = doc.getBody();

    Logger.log(
      `[doPost] deviceName=${deviceName} | insuranceTemplate=${useInsuranceTemplate} | rentalDays=${rentalDays} | insuranceText=${insuranceText}`
    );
    Logger.log(
      `[doPost] deviceCode=${requestData.deviceCode || ""} | foundSN=${foundSN} | templateId=${templateId}`
    );

    const snAsString = String(foundSN || "");
    const finalSNText =
      snAsString.indexOf("错误") !== -1 ||
      snAsString.indexOf("無代號") !== -1 ||
      snAsString.indexOf("无代号") !== -1 ||
      snAsString.indexOf("未找到") !== -1
        ? `${snAsString} (Input Code: ${requestData.deviceCode || ""})`
        : snAsString;

    const replacements = [
      ["{{order_id}}", requestData.orderId, "N/A"],
      ["{{customer_name}}", requestData.customerName, "Unknown Customer"],
      ["{{customer_ic}}", requestData.customer_ic, ""],
      ["{{device_sn}}", finalSNText, ""],
      ["{{accessories_list}}", accessoriesListForDoc, "No accessories"],
      ["{{Insurance}}", insuranceText, ""],
      ["{{Rental_Date}}", rentalDateRange, ""],
      ["{{Rental}}", requestData.RENTAL, "0.00"],
      ["{{security_deposit}}", requestData.security_deposit, "0.00"],
      ["{{device_name}}", deviceName, ""],
    ];

    replacements.forEach(function (entry) {
      replaceTextSafe(bodyContent, entry[0], entry[1], entry[2]);
    });

    doc.saveAndClose();

    const pdfBlob = exportFileAsPdfWithRetry(newFile, `${newFileName}.pdf`);
    const base64Data = Utilities.base64Encode(pdfBlob.getBytes());

    return responseJSON({
      success: true,
      fileName: `${newFileName}.pdf`,
      pdfBase64: base64Data,
      rentalDays: rentalDays,
      insuranceTemplateUsed: useInsuranceTemplate,
      insuranceText: insuranceText,
    });
  } catch (err) {
    Logger.log("GAS runtime error: " + err.toString());
    return responseJSON({ success: false, error: "GAS runtime error: " + err.toString() });
  }
}

function shouldUseInsuranceTemplate(deviceName) {
  const normalizedDeviceName = normalizeLookupKey(deviceName);
  if (!normalizedDeviceName) return false;

  return NORMALIZED_INSURANCE_MODEL_KEYWORDS.some(function (keyword) {
    return matchesModelKeyword(normalizedDeviceName, keyword);
  });
}

function matchesModelKeyword(normalizedDeviceName, normalizedKeyword) {
  if (!normalizedDeviceName || !normalizedKeyword) return false;
  if (normalizedDeviceName === normalizedKeyword) return true;
  if (normalizedDeviceName.indexOf(normalizedKeyword) !== 0) return false;

  const remaining = normalizedDeviceName.slice(normalizedKeyword.length);
  if (!remaining) return true;

  return /^[a-z]+$/.test(remaining);
}

function resolveTemplateId(requestData, useInsuranceTemplate) {
  if (useInsuranceTemplate) {
    return (
      requestData.insuranceTemplateIdFromRetool ||
      requestData.withInsuranceTemplateId ||
      DEFAULT_INSURANCE_TEMPLATE_ID ||
      requestData.templateIdFromRetool ||
      ""
    );
  }

  return (
    requestData.normalTemplateIdFromRetool ||
    requestData.withoutInsuranceTemplateId ||
    DEFAULT_STANDARD_TEMPLATE_ID ||
    requestData.templateIdFromRetool ||
    ""
  );
}

function resolveInsuranceText(requestData, useInsuranceTemplate, rentalDays) {
  if (useInsuranceTemplate && rentalDays >= 30) {
    return "FOC";
  }

  const incomingInsurance = requestData.Insurance;
  if (incomingInsurance === 0) return "";
  if (incomingInsurance === null || incomingInsurance === undefined) return "";

  const normalized = String(incomingInsurance).trim();
  if (!normalized) return "";

  const zeroLikeValues = ["0", "0.0", "0.00", "rm0", "rm0.0", "rm0.00"];
  if (zeroLikeValues.indexOf(normalized.toLowerCase()) !== -1) {
    return "";
  }

  return normalized;
}

function getRentalDays(startDate, endDate) {
  const start = parseInputDate(startDate);
  const end = parseInputDate(endDate);
  if (!start || !end) return 0;

  const msPerDay = 24 * 60 * 60 * 1000;
  const diffMs = end.getTime() - start.getTime();
  if (diffMs < 0) return 0;

  return Math.floor(diffMs / msPerDay) + 1;
}

function parseInputDate(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  const raw = String(value).trim();
  if (!raw) return null;

  const isoMatch = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (isoMatch) {
    return new Date(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3]));
  }

  const slashMatch = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slashMatch) {
    return new Date(Number(slashMatch[3]), Number(slashMatch[2]) - 1, Number(slashMatch[1]));
  }

  const parsed = new Date(raw);
  if (isNaN(parsed.getTime())) return null;

  return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

function formatRentalDateRange(startDate, endDate) {
  return startDate && endDate ? `${startDate} to ${endDate}` : "";
}

function parseAccessoriesList(accessoriesInput) {
  if (!accessoriesInput) return "No accessories";

  if (Array.isArray(accessoriesInput)) {
    return accessoriesInput.length ? accessoriesInput.join("\n") : "No accessories";
  }

  const normalizedInput = String(accessoriesInput).trim();
  if (!normalizedInput) return "No accessories";

  try {
    const parsed = JSON.parse(normalizedInput);
    if (Array.isArray(parsed)) {
      return parsed.length ? parsed.join("\n") : "No accessories";
    }
  } catch (err) {
    Logger.log("Accessories parse fallback used: " + err.toString());
  }

  return normalizedInput;
}

function replaceTextSafe(body, placeholder, value, fallbackValue) {
  const finalValue =
    value === 0 ? "0" : value === null || value === undefined || value === "" ? String(fallbackValue || "") : String(value);

  body.replaceText(escapeForReplaceText(placeholder), finalValue);
}

function escapeForReplaceText(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function normalizeLookupKey(value) {
  return String(value || "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function findDeviceSN(code) {
  if (!code) return "无代号";

  const codeRaw = String(code).trim();
  const codeKey = normalizeLookupKey(codeRaw);
  if (!codeKey) return "无代号";

  Logger.log(`SN lookup: input code=${codeRaw}`);

  try {
    const deviceMap = getCachedDeviceSNMap();
    if (Object.prototype.hasOwnProperty.call(deviceMap, codeKey)) {
      const foundSN = deviceMap[codeKey];
      Logger.log(`SN lookup: map hit=${foundSN}`);
      return foundSN || "SN未找到";
    }

    Logger.log("SN lookup: SN not found");
    return "SN未找到";
  } catch (e) {
    Logger.log("SN lookup: fatal error=" + e.toString());
    return "查找错误";
  }
}

function getCachedDeviceSNMap() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(DEVICE_MAP_CACHE_KEY);

  if (cached) {
    return JSON.parse(cached);
  }

  const sheet = SpreadsheetApp.openById(DEVICE_SPREADSHEET_ID).getSheetByName(DEVICE_SHEET_NAME);
  if (!sheet) {
    throw new Error("Sheet名错误");
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return {};
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
  const deviceMap = {};

  values.forEach(function (row) {
    const codeKey = normalizeLookupKey(row[0]);
    if (!codeKey) return;

    deviceMap[codeKey] = String(row[6] || "");
  });

  cache.put(DEVICE_MAP_CACHE_KEY, JSON.stringify(deviceMap), DEVICE_MAP_CACHE_TTL_SECONDS);
  return deviceMap;
}

function getOrCreateOutputFolder(folderName) {
  const properties = PropertiesService.getScriptProperties();
  const cachedFolderId = properties.getProperty(OUTPUT_FOLDER_ID_PROPERTY);

  if (cachedFolderId) {
    try {
      return DriveApp.getFolderById(cachedFolderId);
    } catch (err) {
      Logger.log("Cached output folder is invalid, searching again.");
    }
  }

  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  properties.setProperty(OUTPUT_FOLDER_ID_PROPERTY, folder.getId());
  return folder;
}

function exportFileAsPdfWithRetry(file, pdfFileName) {
  let lastError;

  for (let attempt = 0; attempt < 4; attempt++) {
    try {
      if (attempt > 0) {
        Utilities.sleep(200 * attempt);
      }

      return file.getAs("application/pdf").setName(pdfFileName);
    } catch (err) {
      lastError = err;
      Logger.log(`PDF export retry ${attempt + 1} failed: ${err}`);
    }
  }

  throw lastError;
}

function responseJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function forceAuthAndTest() {
  const id = DEVICE_SPREADSHEET_ID;

  Logger.log("Trying to open spreadsheet...");
  const ss = SpreadsheetApp.openById(id);
  Logger.log("Opened spreadsheet: " + ss.getName());

  const sheet = ss.getSheetByName(DEVICE_SHEET_NAME);
  if (sheet) {
    Logger.log("Found sheet: " + DEVICE_SHEET_NAME);
  } else {
    Logger.log(`Sheet not found: ${DEVICE_SHEET_NAME}`);
  }
}
