import fs from "node:fs";
import path from "node:path";
import * as XLSX from "xlsx";

export const GROUPS_BY_CAMPUS = {
  "1": [
    "601", "602", "605", "606", "607", "608", "609", "613", "614", "615а", "623",
    "501", "502", "506", "507", "508", "509", "514", "515а", "516", "517а", "517в", "524",
    "401", "407", "408", "413", "414", "415а", "416", "417", "417в", "418", "518",
    "22", "23", "24", "29", "31", "32"
  ],
  "2": [
    "603", "604", "605", "606", "610", "611", "612",
    "618в", "619в", "620в", "621в",
    "503", "510а", "510в", "519а", "520а", "521а",
    "405", "410", "419в", "420а", "420в", "421в",
    "26", "27", "34"
  ]
};

const MONTHS_RU = {
  января: "01", феврале: "02", февраля: "02", марта: "03", апреля: "04",
  мая: "05", июня: "06", июля: "07", августа: "08", сентября: "09",
  октября: "10", ноября: "11", декабря: "12"
};

function getDayNameRu(dateStr) {
  const [y, m, d] = String(dateStr || "").split("-").map(Number);
  if (!y || !m || !d) return "";
  const names = ["Воскресенье", "Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"];
  return names[new Date(Date.UTC(y, m - 1, d)).getUTCDay()] || "";
}

function extractDateFromRows(rows, hintText = "") {
  const flatText = [
    hintText,
    ...rows.slice(0, 12).map((r) => (Array.isArray(r) ? r.join(" ") : ""))
  ].join(" ");

  // Формат из имени файла вида Шабулина 14.12.2026 15.36.xlsx
  const fileDotMatch = String(hintText || "").match(/\b(\d{1,2})\.(\d{1,2})\.(20\d{2}|\d{2})\b/);
  if (fileDotMatch) {
    const dd = fileDotMatch[1].padStart(2, "0");
    const mm = fileDotMatch[2].padStart(2, "0");
    const yyyy = fileDotMatch[3].length === 2 ? `20${fileDotMatch[3]}` : fileDotMatch[3];
    return `${yyyy}-${mm}-${dd}`;
  }

  const fileMatch = String(hintText || "").match(/\/(20\d{2})(\d{2})(\d{2})\d{6}/);
  const fallbackYear = fileMatch ? fileMatch[1] : String(new Date().getUTCFullYear());

  // 1. Формат ДД.ММ.ГГГГ или ДД.ММ.ГГ в таблице
  const dotMatch = flatText.match(/\b(\d{1,2})\.(\d{1,2})\.(20\d{2}|\d{2})\b/);
  if (dotMatch) {
    const dd = dotMatch[1].padStart(2, "0");
    const mm = dotMatch[2].padStart(2, "0");
    const yyyy = dotMatch[3].length === 2 ? `20${dotMatch[3]}` : dotMatch[3];
    return `${yyyy}-${mm}-${dd}`;
  }

  // 2. Формат «14 декабря 2026» или «на 15-е декабря»
  const ruMatch = flatText.toLowerCase().match(
    /(?:\bна\s+)?(\d{1,2})(?:-(?:е|го|й))?\s+(января|февраля|феврале|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)(?:\s+(20\d{2}))?\b/
  );
  if (ruMatch) {
    const dd = ruMatch[1].padStart(2, "0");
    const mm = MONTHS_RU[ruMatch[2]];
    const yyyy = ruMatch[3] || fallbackYear;
    if (mm) return `${yyyy}-${mm}-${dd}`;
  }

  // 3. Префикс YYYYMMDDHHMMSS
  if (fileMatch) {
    return `${fileMatch[1]}-${fileMatch[2]}-${fileMatch[3]}`;
  }

  return null;
}

export function detectCampusFromMetaOrRows(rows, meta = {}) {
  if (meta.campus === "1" || meta.campus === "2") return meta.campus;

  const label = `${meta.fileName || ""} ${meta.fileUrl || ""} ${meta.caption || ""}`.toLowerCase();
  if (label.includes("шабулин") || label.includes("shabulina") || label.includes("/shab/")) {
    return "2";
  }
  if (label.includes("солнеч") || label.includes("solnechnaya") || label.includes("/soln/")) {
    return "1";
  }

  const topCells = rows
    .slice(0, 15)
    .flat()
    .map((v) => String(v || "").trim().toLowerCase());

  let score1 = 0;
  let score2 = 0;
  for (const val of topCells) {
    if (GROUPS_BY_CAMPUS["1"].includes(val)) score1++;
    if (GROUPS_BY_CAMPUS["2"].includes(val)) score2++;
  }
  return score1 > score2 ? "1" : "2";
}

function parseCellText(rawText) {
  const cleaned = String(rawText || "").replace(/\s+/g, " ").trim();
  if (!cleaned) return null;

  const upper = cleaned.toUpperCase();
  if (upper === "ПП" || upper === "УП" || upper.includes("САМОПОДГОТОВКИ")) {
    return { subject: cleaned, teacher: "", room: "" };
  }

  const parts = cleaned.split(",").map((s) => s.trim()).filter(Boolean);
  const subject = parts[0] || cleaned;
  const rooms = [];
  const teachers = [];

  for (const token of parts.slice(1)) {
    if (/^(с\/з|спортзал|\d+[а-яa-z]*)$/i.test(token)) {
      rooms.push(token);
    } else {
      teachers.push(token);
    }
  }

  return { subject, teacher: teachers.join(", "), room: rooms.join(" / ") };
}

export function parseXlsxBuffer(buffer, meta = {}) {
  const wb = XLSX.read(buffer, { type: "buffer" });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });

  const campus = detectCampusFromMetaOrRows(rows, meta);
  const hint = `${meta.fileName || ""} ${meta.fileUrl || ""}`;
  const date = extractDateFromRows(rows, hint);
  if (!date) {
    throw new Error(`Не удалось определить дату расписания (${hint || "без имени файла"})`);
  }

  const groupsList = GROUPS_BY_CAMPUS[campus] || GROUPS_BY_CAMPUS["2"];
  let headerRowIdx = -1;
  const groupColMap = new Map();

  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const row = rows[r] || [];
    let found = 0;
    for (let c = 0; c < row.length; c++) {
      const val = String(row[c] || "").trim().toLowerCase();
      if (groupsList.includes(val)) {
        groupColMap.set(c, val);
        found++;
      }
    }
    if (found >= 2) {
      headerRowIdx = r;
      break;
    }
  }

  const byGroup = {};
  if (headerRowIdx !== -1) {
    for (const [colIdx, gName] of groupColMap.entries()) {
      const rawLessons = [];
      for (let r = headerRowIdx + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        const leftCell = String(row[colIdx - 1] || "").trim();
        if (!/^\d{1,2}$/.test(leftCell)) continue;

        const parsed = parseCellText(row[colIdx]);
        if (parsed) {
          rawLessons.push({ lessonNum: Number(leftCell), ...parsed });
        }
      }

      const merged = [];
      for (const entry of rawLessons) {
        const prev = merged[merged.length - 1];
        if (
          prev &&
          prev.subject === entry.subject &&
          prev.teacher === entry.teacher &&
          prev.room === entry.room &&
          entry.lessonNum <= prev.lessonTo + 1
        ) {
          prev.lessonTo = Math.max(prev.lessonTo, entry.lessonNum);
        } else {
          merged.push({
            lessonFrom: entry.lessonNum,
            lessonTo: entry.lessonNum,
            subject: entry.subject,
            teacher: entry.teacher,
            room: entry.room
          });
        }
      }

      const hasPractice = merged.some(
        (m) => /^(ПП|УП)$/i.test(m.subject.trim()) || m.subject.toUpperCase().includes("САМОПОДГОТОВКИ")
      );

      byGroup[gName] = {
        status: merged.length ? (hasPractice ? merged[0].subject : "Учебный день") : "Занятий нет",
        items: merged
      };
    }
  }

  return {
    campus,
    date,
    dayName: getDayNameRu(date),
    fileUrl: meta.fileUrl || "",
    fileName: meta.fileName || "",
    source: meta.source || "unknown",
    byGroup
  };
}

async function fetchWithTimeout(url, timeoutMs = 15000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, {
      signal: controller.signal,
      headers: {
        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": "https://polytech-rzn.ru/"
      }
    });
  } finally {
    clearTimeout(timer);
  }
}

export function syncXlsxBuffer(buffer, meta = {}, dataPath = path.join(process.cwd(), "data", "schedules.json")) {
  const parsed = parseXlsxBuffer(buffer, meta);
  const currentData = fs.existsSync(dataPath)
    ? JSON.parse(fs.readFileSync(dataPath, "utf8"))
    : { byCampusDate: {} };

  const byCampusDate = { ...(currentData.byCampusDate || {}) };
  const key = `${parsed.campus}:${parsed.date}`;
  const existing = byCampusDate[key];

  const incomingUpdatedAt = meta.publishedAt || new Date().toISOString();
  const existingUpdatedAt = existing?.updatedAt || "";

  // Защита от перезаписи более свежей записи старой версией
  if (existing && existingUpdatedAt && incomingUpdatedAt < existingUpdatedAt) {
    return { updated: false, reason: "older_version", key, parsed };
  }

  const nextEntry = {
    dayName: parsed.dayName,
    fileUrl: parsed.fileUrl,
    fileName: parsed.fileName,
    source: parsed.source,
    updatedAt: incomingUpdatedAt,
    byGroup: parsed.byGroup
  };

  const prevComparable = existing ? JSON.stringify({ ...existing, updatedAt: undefined }) : "";
  const nextComparable = JSON.stringify({ ...nextEntry, updatedAt: undefined });

  if (prevComparable === nextComparable) {
    return { updated: false, reason: "no_changes", key, parsed };
  }

  byCampusDate[key] = nextEntry;
  fs.mkdirSync(path.dirname(dataPath), { recursive: true });
  fs.writeFileSync(dataPath, JSON.stringify({ byCampusDate }, null, 2) + "\n", "utf8");

  return { updated: true, reason: "updated", key, parsed };
}

async function parseXlsxUrl(fileUrl, campus) {
  const res = await fetchWithTimeout(fileUrl);
  if (!res.ok) throw new Error(`HTTP ${res.status} при скачивании ${fileUrl}`);
  const arrBuf = await res.arrayBuffer();
  return syncXlsxBuffer(Buffer.from(arrBuf), {
    campus,
    fileUrl,
    fileName: path.basename(new URL(fileUrl).pathname),
    source: "web"
  });
}

async function discoverUrlsFromPage(pageUrl) {
  const res = await fetchWithTimeout(pageUrl);
  if (!res.ok) throw new Error(`HTTP ${res.status} при открытии ${pageUrl}`);
  const html = await res.text();
  const matches = [
    ...html.matchAll(/(?:Skachat|OpenWordOrExcel)\(\s*["']([^"']+\.xlsx)["']\s*\)/gi)
  ].map((m) => new URL(m[1].trim(), pageUrl).toString());

  return {
    shabUrl: matches.find((u) => u.includes("/shab/") || u.includes("shabulina")) || "",
    solnUrl: matches.find((u) => u.includes("/soln/") || u.includes("solnechnaya")) || ""
  };
}

async function main() {
  let shabUrl = (process.env.SHAB_XLSX_URL || "").trim();
  let solnUrl = (process.env.SOLN_XLSX_URL || "").trim();
  const pageUrl = (process.env.SCHEDULE_PAGE_URL || "").trim();

  if (pageUrl && (!shabUrl || !solnUrl)) {
    try {
      const found = await discoverUrlsFromPage(pageUrl);
      if (!shabUrl) shabUrl = found.shabUrl;
      if (!solnUrl) solnUrl = found.solnUrl;
    } catch (err) {
      console.warn(`Не удалось просканировать страницу расписания ${pageUrl}: ${err.message}`);
    }
  }

  const sources = [
    { campus: "2", url: shabUrl },
    { campus: "1", url: solnUrl }
  ].filter((s) => Boolean(s.url));

  let okCount = 0;
  let updatedCount = 0;

  for (const src of sources) {
    try {
      const result = await parseXlsxUrl(src.url, src.campus);
      okCount++;
      if (result.updated) {
        updatedCount++;
        console.log(`Обновлено ${result.key} (${result.parsed.dayName}), групп: ${Object.keys(result.parsed.byGroup).length}`);
      } else {
        console.log(`Без изменений для ${result.key} (${result.reason})`);
      }
    } catch (err) {
      console.warn(`Пропуск источника (${src.url}): ${err.message}`);
    }
  }

  if (okCount === 0 && sources.length > 0) {
    throw new Error("Ни один источник расписания не удалось загрузить или распарсить.");
  }

  if (updatedCount === 0) {
    console.log("Изменений в расписании нет.");
  }
}

const isDirectRun = process.argv[1] && path.resolve(process.argv[1]) === path.resolve(new URL(import.meta.url).pathname);
if (isDirectRun) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}
