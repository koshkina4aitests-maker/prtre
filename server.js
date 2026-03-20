const express = require("express");
const path = require("path");

const app = express();
const PORT = process.env.PORT || 3000;
const MAX_CALENDAR_ITEMS = 100;

app.use(express.json({ limit: "1mb" }));
app.use(express.static(path.join(__dirname, "public")));

app.post("/api/calendar/events", async (req, res) => {
  const { hostname, login, password, ewsPath, rangeDays } = req.body ?? {};

  if (!hostname || !login || !password) {
    return res.status(400).json({
      error: "Поля hostname, login и password обязательны.",
    });
  }

  const days = Number(rangeDays) > 0 ? Math.min(Number(rangeDays), 180) : 30;
  const start = new Date();
  const end = new Date(start);
  end.setDate(end.getDate() + days);

  try {
    const ewsUrl = buildEwsUrl(hostname, ewsPath);
    const itemIds = await fetchCalendarItemIds(ewsUrl, login, password, start, end);
    if (itemIds.length === 0) {
      return res.json({ events: [] });
    }

    const events = await fetchCalendarItems(ewsUrl, login, password, itemIds);
    return res.json({ events });
  } catch (error) {
    return res.status(502).json({
      error: "Не удалось получить календарь через EWS.",
      details: error.message,
    });
  }
});

app.use((_req, res) => {
  res.sendFile(path.join(__dirname, "public", "index.html"));
});

app.listen(PORT, () => {
  console.log(`Server is running on http://localhost:${PORT}`);
});

function buildEwsUrl(hostname, ewsPath = "/EWS/Exchange.asmx") {
  const normalizedHost = hostname.startsWith("http://") || hostname.startsWith("https://")
    ? hostname
    : `https://${hostname}`;
  return new URL(ewsPath, normalizedHost).toString();
}

async function fetchCalendarItemIds(ewsUrl, login, password, start, end) {
  const startIso = start.toISOString();
  const endIso = end.toISOString();
  const soapBody = `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"
               xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"
               xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
  <soap:Header>
    <t:RequestServerVersion Version="Exchange2013" />
  </soap:Header>
  <soap:Body>
    <m:FindItem Traversal="Shallow">
      <m:ItemShape>
        <t:BaseShape>IdOnly</t:BaseShape>
      </m:ItemShape>
      <m:CalendarView StartDate="${startIso}" EndDate="${endIso}" MaxEntriesReturned="${MAX_CALENDAR_ITEMS}" />
      <m:ParentFolderIds>
        <t:DistinguishedFolderId Id="calendar" />
      </m:ParentFolderIds>
    </m:FindItem>
  </soap:Body>
</soap:Envelope>`;

  const xml = await sendEwsRequest(ewsUrl, login, password, soapBody, "FindItem");
  throwOnEwsError(xml);

  const idRegex = /<(?:\w+:)?ItemId\b[^>]*\bId="([^"]+)"[^>]*\bChangeKey="([^"]+)"/g;
  const ids = [];
  for (const match of xml.matchAll(idRegex)) {
    ids.push({ id: decodeXml(match[1]), changeKey: decodeXml(match[2]) });
  }
  return ids;
}

async function fetchCalendarItems(ewsUrl, login, password, itemIds) {
  const itemIdsXml = itemIds
    .map(({ id, changeKey }) => `<t:ItemId Id="${escapeXml(id)}" ChangeKey="${escapeXml(changeKey)}" />`)
    .join("");

  const soapBody = `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"
               xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"
               xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
  <soap:Header>
    <t:RequestServerVersion Version="Exchange2013" />
  </soap:Header>
  <soap:Body>
    <m:GetItem>
      <m:ItemShape>
        <t:BaseShape>AllProperties</t:BaseShape>
      </m:ItemShape>
      <m:ItemIds>${itemIdsXml}</m:ItemIds>
    </m:GetItem>
  </soap:Body>
</soap:Envelope>`;

  const xml = await sendEwsRequest(ewsUrl, login, password, soapBody, "GetItem");
  throwOnEwsError(xml);

  const itemRegex = /<(?:\w+:)?CalendarItem\b[\s\S]*?<\/(?:\w+:)?CalendarItem>/g;
  const items = xml.match(itemRegex) ?? [];
  const events = items.map((itemXml) => {
    const itemIdMatch = itemXml.match(/<(?:\w+:)?ItemId\b[^>]*\bId="([^"]+)"/);
    return {
      id: decodeXml(itemIdMatch?.[1] ?? ""),
      subject: readTag(itemXml, "Subject") || "(Без темы)",
      start: readTag(itemXml, "Start"),
      end: readTag(itemXml, "End"),
      location: readTag(itemXml, "Location"),
      isAllDay: readTag(itemXml, "IsAllDayEvent") === "true",
      organizer: readTag(readTag(itemXml, "Organizer"), "Name") || "",
    };
  });

  return events
    .filter((event) => event.start && event.end)
    .sort((a, b) => new Date(a.start).getTime() - new Date(b.start).getTime());
}

async function sendEwsRequest(ewsUrl, login, password, body, action) {
  const auth = Buffer.from(`${login}:${password}`).toString("base64");
  const response = await fetch(ewsUrl, {
    method: "POST",
    headers: {
      "Content-Type": "text/xml; charset=utf-8",
      SOAPAction: `http://schemas.microsoft.com/exchange/services/2006/messages/${action}`,
      Authorization: `Basic ${auth}`,
    },
    body,
  });

  const xml = await response.text();
  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: ${trim(xml, 350)}`);
  }
  return xml;
}

function readTag(xml, tagName) {
  if (!xml) {
    return "";
  }
  const regex = new RegExp(`<(?:\\w+:)?${tagName}>([\\s\\S]*?)<\\/(?:\\w+:)?${tagName}>`);
  const match = xml.match(regex);
  return decodeXml(match?.[1]?.trim() ?? "");
}

function throwOnEwsError(xml) {
  const responseCode = readTag(xml, "ResponseCode");
  if (responseCode && responseCode !== "NoError") {
    const messageText = readTag(xml, "MessageText");
    throw new Error(`${responseCode}${messageText ? `: ${messageText}` : ""}`);
  }
}

function escapeXml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function decodeXml(value) {
  return String(value)
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&amp;", "&");
}

function trim(value, maxLength) {
  const clean = String(value).replace(/\s+/g, " ").trim();
  if (clean.length <= maxLength) {
    return clean;
  }
  return `${clean.slice(0, maxLength)}...`;
}
