import fs from "node:fs";
import path from "node:path";

const BELL_SCHEDULES = {
  monday: {
    title: "Понедельник",
    shift1: [
      { lesson: 0, start: "07:45", end: "08:10" },
      { lesson: 1, start: "08:15", end: "08:55" },
      { lesson: 2, start: "09:00", end: "09:40" },
      { lesson: 3, start: "09:45", end: "10:25" },
      { lesson: 4, start: "10:30", end: "11:10", breakAfterMin: 10 },
      { lesson: 5, start: "11:20", end: "12:00" },
      { lesson: 6, start: "12:05", end: "12:45", breakAfterMin: 15 }
    ],
    shift2: [
      { lesson: 0, start: "13:00", end: "13:25" },
      { lesson: 7, start: "13:30", end: "14:10" },
      { lesson: 8, start: "14:15", end: "14:55" },
      { lesson: 9, start: "15:00", end: "15:40" },
      { lesson: 10, start: "15:45", end: "16:25" },
      { lesson: 11, start: "16:30", end: "17:10" },
      { lesson: 12, start: "17:15", end: "17:55" },
      { lesson: 13, start: "18:00", end: "18:40" },
      { lesson: 14, start: "18:45", end: "19:25" }
    ]
  },
  regular: {
    title: "Вторник–Пятница",
    shift1: [
      { lesson: 1, start: "08:00", end: "08:40" },
      { lesson: 2, start: "08:45", end: "09:25" },
      { lesson: 3, start: "09:30", end: "10:10" },
      { lesson: 4, start: "10:15", end: "10:55", breakAfterMin: 10 },
      { lesson: 5, start: "11:05", end: "11:45" },
      { lesson: 6, start: "11:50", end: "12:30", breakAfterMin: 15 }
    ],
    shift2: [
      { lesson: 7, start: "12:45", end: "13:25" },
      { lesson: 8, start: "13:30", end: "14:10" },
      { lesson: 9, start: "14:15", end: "14:55" },
      { lesson: 10, start: "15:00", end: "15:40" },
      { lesson: 11, start: "15:45", end: "16:25" },
      { lesson: 12, start: "16:30", end: "17:10" },
      { lesson: 13, start: "17:15", end: "17:55" },
      { lesson: 14, start: "18:00", end: "18:40" }
    ]
  }
};

function loadSchedulesData() {
  const filePath = path.join(process.cwd(), "data", "schedules.json");
  if (!fs.existsSync(filePath)) {
    return { byCampusDate: {} };
  }
  try {
    return JSON.parse(fs.readFileSync(filePath, "utf8"));
  } catch {
    return { byCampusDate: {} };
  }
}

function getBellTypeForDate(dateStr) {
  const [y, m, d] = String(dateStr || "").split("-").map(Number);
  if (!y || !m || !d) return "regular";
  return new Date(Date.UTC(y, m - 1, d)).getUTCDay() === 1 ? "monday" : "regular";
}

function getDayNameRu(dateStr) {
  const [y, m, d] = String(dateStr || "").split("-").map(Number);
  if (!y || !m || !d) return "";
  const names = [
    "Воскресенье", "Понедельник", "Вторник", "Среда",
    "Четверг", "Пятница", "Суббота"
  ];
  return names[new Date(Date.UTC(y, m - 1, d)).getUTCDay()] || "";
}

function sortGroupsSmart(groups) {
  return [...new Set(groups)].sort((a, b) =>
    a.localeCompare(b, "ru", { numeric: true, sensitivity: "base" })
  );
}

function enrichItemWithBells(item, bellType) {
  const grid = BELL_SCHEDULES[bellType];
  const allLessons = [...grid.shift1, ...grid.shift2];
  const fromLesson = Number(item.lessonFrom ?? 1);
  const toLesson = Number(item.lessonTo ?? fromLesson);

  const firstBell = allLessons.find((b) => b.lesson === fromLesson);
  const lastBell = [...allLessons].reverse().find((b) => b.lesson === toLesson);

  const pairFrom = fromLesson === 0 ? 0 : Math.ceil(fromLesson / 2);
  const pairTo = toLesson === 0 ? 0 : Math.ceil(toLesson / 2);
  const pairLabel =
    fromLesson === 0 && toLesson === 0
      ? "0-й урок"
      : pairFrom === pairTo
        ? `${pairFrom}-я пара`
        : `${pairFrom}–${pairTo} пары`;

  return {
    lessonFrom: fromLesson,
    lessonTo: toLesson,
    subject: String(item.subject || ""),
    teacher: String(item.teacher || ""),
    room: String(item.room || ""),
    pairLabel,
    lessonsLabel: fromLesson === toLesson ? `${fromLesson} ур.` : `${fromLesson}–${toLesson} ур.`,
    time: firstBell && lastBell ? `${firstBell.start}–${lastBell.end}` : "",
    shift: toLesson <= 6 ? 1 : 2
  };
}

export default function handler(req, res) {
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization");

  if (req.method === "OPTIONS") {
    res.statusCode = 204;
    res.end();
    return;
  }

  const host = req.headers.host || "localhost";
  const url = new URL(req.url || "/", `https://${host}`);

  const campus = String(url.searchParams.get("campus") || "2").trim();
  const mode = String(url.searchParams.get("mode") || "auto").trim().toLowerCase();
  const requestedDate = String(url.searchParams.get("date") || "").trim();

  // По умолчанию берём время по МСК (UTC+3)
  const nowMsk = new Date(Date.now() + 3 * 60 * 60 * 1000);
  const pad = (n) => String(n).padStart(2, "0");
  const todayDate = `${nowMsk.getUTCFullYear()}-${pad(nowMsk.getUTCMonth() + 1)}-${pad(nowMsk.getUTCDate())}`;

  const store = loadSchedulesData();
  const byCampusDate = store.byCampusDate || {};

  // Берём только записи с реальным fileUrl из парсера, чтобы старые пустые/тестовые блоки не мешали
  const campusEntries = Object.entries(byCampusDate)
    .filter(([key, val]) => key.startsWith(`${campus}:`) && Boolean(val && val.fileUrl))
    .map(([key, val]) => ({
      date: key.slice(campus.length + 1),
      block: val
    }))
    .sort((a, b) => a.date.localeCompare(b.date));

  const availableDates = campusEntries.map((e) => e.date);
  const latestPublishedDate = availableDates[availableDates.length - 1] || todayDate;

  let selectedDate = todayDate;
  let resolvedMode = "today";

  if (mode === "date" && requestedDate) {
    selectedDate = requestedDate;
    resolvedMode = "date";
  } else if (mode === "today") {
    selectedDate = todayDate;
    resolvedMode = "today";
  } else {
    selectedDate = latestPublishedDate >= todayDate ? latestPublishedDate : todayDate;
    resolvedMode = selectedDate > todayDate ? "auto_next_published" : "auto_today";
  }

  const selectedEntry =
    campusEntries.find((e) => e.date === selectedDate) ||
    campusEntries[campusEntries.length - 1] ||
    null;
  const dayBlock = selectedEntry?.block || byCampusDate[`${campus}:${selectedDate}`] || null;

  // Собираем список групп из выбранного дня (а если пусто — из всех доступных дней корпуса)
  const dayGroups = Object.keys(dayBlock?.byGroup || {});
  const fallbackGroups = campusEntries.flatMap((e) => Object.keys(e.block?.byGroup || {}));
  const availableGroups = sortGroupsSmart(dayGroups.length ? dayGroups : fallbackGroups);

  const rawGroupParam = String(url.searchParams.get("group") || "").trim().toLowerCase();
  const defaultGroup = availableGroups.includes("420в")
    ? "420в"
    : availableGroups[0] || (campus === "2" ? "420в" : "601");
  const group = rawGroupParam || defaultGroup;

  const rawEntry = dayBlock?.byGroup?.[group] || null;

  const bellType = getBellTypeForDate(selectedDate);
  const activeBells = BELL_SCHEDULES[bellType];
  const lessons = rawEntry
    ? (rawEntry.items || []).map((item) => enrichItemWithBells(item, bellType))
    : [];

  const activeShifts = [...new Set(lessons.map((l) => l.shift))];
  const currentShift = activeShifts[0] || 1;
  const dayName = dayBlock?.dayName || getDayNameRu(selectedDate);

  const schedule = {
    date: selectedDate,
    dayName,
    status: rawEntry
      ? rawEntry.status || "Учебный день"
      : availableDates.length === 0
        ? "Расписание пока не добавлено в data/schedules.json"
        : "На выбранный день расписание для группы не найдено",
    activeShifts: activeShifts.length ? activeShifts : [1],
    lessons,
    sourceUrl: dayBlock?.fileUrl || null
  };

  const widget = {
    header: {
      title: `РПТК • ${campus === "2" ? "Шабулина" : "Солнечная"} • ${group.toUpperCase()}`,
      subtitle: `${dayName} ${selectedDate} • ${resolvedMode.startsWith("auto") ? "АВТО" : "СЕГОДНЯ"}`
    },
    leftColumn: {
      title: "Расписание",
      status: schedule.status,
      highlight: lessons[0] || null,
      items: lessons
    },
    rightColumn: {
      title: `Звонки (${activeBells.title}, ${currentShift} см.)`,
      bellType,
      shift: currentShift,
      bells: currentShift === 2 ? activeBells.shift2 : activeBells.shift1,
      allBells: activeBells
    },
    controls: {
      mode: resolvedMode,
      canToggleToday: true,
      availableDates,
      availableGroups
    }
  };

  res.statusCode = 200;
  res.end(
    JSON.stringify(
      {
        campus,
        group,
        availableGroups,
        todayDate,
        latestPublishedDate,
        availableDates,
        mode: resolvedMode,
        bells: { type: bellType, ...activeBells },
        schedule,
        widget
      },
      null,
      2
    )
  );
}
