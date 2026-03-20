const form = document.getElementById("connection-form");
const statusNode = document.getElementById("status");
const gridNode = document.getElementById("calendar-grid");
const monthTitleNode = document.getElementById("month-title");
const prevMonthButton = document.getElementById("prev-month");
const nextMonthButton = document.getElementById("next-month");
const loadButton = document.getElementById("load-button");
const authModeNode = document.getElementById("auth-mode");
const oauth2FieldsNode = document.getElementById("oauth2-fields");
const basicFieldsNode = document.getElementById("basic-fields");

let currentMonth = new Date();
currentMonth = new Date(currentMonth.getFullYear(), currentMonth.getMonth(), 1);
let events = [];

renderCalendar();
syncAuthModeVisibility();

authModeNode.addEventListener("change", syncAuthModeVisibility);

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  setStatus("Загрузка событий...", false);
  loadButton.disabled = true;

  const formData = new FormData(form);
  const payload = {
    hostname: String(formData.get("hostname") || "").trim(),
    authMode: String(formData.get("authMode") || "oauth2"),
    login: String(formData.get("login") || "").trim(),
    password: String(formData.get("password") || ""),
    ewsPath: String(formData.get("ewsPath") || "").trim() || "/EWS/Exchange.asmx",
    rangeDays: Number(formData.get("rangeDays") || 30),
    oauth2: {
      tokenEndpoint: String(formData.get("oauthTokenEndpoint") || "").trim(),
      clientId: String(formData.get("oauthClientId") || "").trim(),
      clientSecret: String(formData.get("oauthClientSecret") || ""),
      scope: String(formData.get("oauthScope") || "").trim(),
      grantType: String(formData.get("oauthGrantType") || "client_credentials").trim() || "client_credentials",
      accessToken: String(formData.get("oauthAccessToken") || "").trim(),
    },
  };

  try {
    const response = await fetch("/api/calendar/events", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify(payload),
    });
    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.details || data.error || "Неизвестная ошибка");
    }

    events = (data.events || []).map((item) => ({
      ...item,
      startDate: new Date(item.start),
      endDate: new Date(item.end),
    })).filter((item) => !Number.isNaN(item.startDate.getTime()));

    if (events.length > 0) {
      currentMonth = new Date(events[0].startDate.getFullYear(), events[0].startDate.getMonth(), 1);
    }

    renderCalendar();
    setStatus(`Загружено событий: ${events.length}`, false);
  } catch (error) {
    setStatus(`Ошибка: ${error.message}`, true);
  } finally {
    loadButton.disabled = false;
  }
});

prevMonthButton.addEventListener("click", () => {
  currentMonth = new Date(currentMonth.getFullYear(), currentMonth.getMonth() - 1, 1);
  renderCalendar();
});

nextMonthButton.addEventListener("click", () => {
  currentMonth = new Date(currentMonth.getFullYear(), currentMonth.getMonth() + 1, 1);
  renderCalendar();
});

function renderCalendar() {
  monthTitleNode.textContent = currentMonth.toLocaleDateString("ru-RU", {
    month: "long",
    year: "numeric",
  });
  gridNode.innerHTML = "";

  const monthStart = new Date(currentMonth.getFullYear(), currentMonth.getMonth(), 1);
  const monthEnd = new Date(currentMonth.getFullYear(), currentMonth.getMonth() + 1, 0);
  const firstWeekday = toMondayStartIndex(monthStart.getDay());
  const gridStart = new Date(monthStart);
  gridStart.setDate(monthStart.getDate() - firstWeekday);

  const eventsByDay = groupEventsByDay(events);
  const todayKey = toDateKey(new Date());

  for (let i = 0; i < 42; i += 1) {
    const dayDate = new Date(gridStart);
    dayDate.setDate(gridStart.getDate() + i);
    const dayKey = toDateKey(dayDate);

    const dayNode = document.createElement("article");
    dayNode.className = "day";
    if (dayDate < monthStart || dayDate > monthEnd) {
      dayNode.classList.add("other-month");
    }
    if (dayKey === todayKey) {
      dayNode.classList.add("today");
    }

    const dayNumberNode = document.createElement("div");
    dayNumberNode.className = "day-number";
    dayNumberNode.textContent = String(dayDate.getDate());
    dayNode.append(dayNumberNode);

    const dayEvents = eventsByDay.get(dayKey) || [];
    dayEvents.slice(0, 3).forEach((item) => {
      const eventNode = document.createElement("div");
      eventNode.className = "event";

      const timeNode = document.createElement("span");
      timeNode.className = "event-time";
      timeNode.textContent = item.isAllDay ? "Весь день" : formatTime(item.startDate);

      const subjectNode = document.createElement("span");
      subjectNode.className = "event-subject";
      subjectNode.textContent = item.subject || "(Без темы)";
      subjectNode.title = [item.subject, item.location].filter(Boolean).join(" • ");

      eventNode.append(timeNode, subjectNode);
      dayNode.append(eventNode);
    });

    if (dayEvents.length > 3) {
      const moreNode = document.createElement("div");
      moreNode.className = "more";
      moreNode.textContent = `+ еще ${dayEvents.length - 3}`;
      dayNode.append(moreNode);
    }

    gridNode.append(dayNode);
  }
}

function groupEventsByDay(items) {
  const map = new Map();
  items.forEach((item) => {
    const key = toDateKey(item.startDate);
    if (!map.has(key)) {
      map.set(key, []);
    }
    map.get(key).push(item);
  });

  map.forEach((list) => {
    list.sort((a, b) => a.startDate.getTime() - b.startDate.getTime());
  });
  return map;
}

function setStatus(message, isError) {
  statusNode.textContent = message;
  statusNode.classList.toggle("error", Boolean(isError));
}

function syncAuthModeVisibility() {
  const isOauth2 = authModeNode.value === "oauth2";
  oauth2FieldsNode.classList.toggle("hidden", !isOauth2);
  basicFieldsNode.classList.toggle("hidden", isOauth2);
}

function toDateKey(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function toMondayStartIndex(day) {
  return day === 0 ? 6 : day - 1;
}

function formatTime(date) {
  return date.toLocaleTimeString("ru-RU", {
    hour: "2-digit",
    minute: "2-digit",
  });
}
