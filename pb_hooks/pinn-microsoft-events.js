// Microsoft Graph events for the calendar mirror. All conversion is local.
const PROP = "String {00020329-0000-0000-C000-000000000046} Name pinnUid";

function uidOf(item) {
    const stored = (item.singleValueExtendedProperties || []).find(p => p.id === PROP && p.value);
    return stored ? stored.value : item.iCalUId;
}

function icsText(value) {
    return String(value || "").replace(/([\\;,])/g, "\\$1").replace(/\r\n?|\n/g, "\\n");
}

// Graph normally returns plain text. Some responses still contain the HTML body.
const entities = {
    amp: "&", quot: '"', apos: "'", lt: "<", gt: ">", nbsp: " ", ndash: "–", mdash: "—", hellip: "…",
    lsquo: "‘", rsquo: "’", ldquo: "“", rdquo: "”", bull: "•", euro: "€", copy: "©",
    auml: "ä", ouml: "ö", uuml: "ü", Auml: "Ä", Ouml: "Ö", Uuml: "Ü", szlig: "ß",
};
function notesOf(body) {
    let text = String((body && body.content) || "");
    if (body && String(body.contentType).toLowerCase() === "html") {
        text = text.replace(/<!--[\s\S]*?-->/g, "")
            .replace(/<(head|style|script)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, "")
            .replace(/<(br|\/p|\/div|\/li|\/tr)\b[^>]*>/gi, "\n")
            .replace(/<[^>]*>/g, "")
            .replace(/&(#x[\da-f]+|#\d+|[a-z]+);/gi, (whole, name) => {
                if (name[0] !== "#") return Object.prototype.hasOwnProperty.call(entities, name) ? entities[name] : whole;
                const code = name[1].toLowerCase() === "x" ? parseInt(name.slice(2), 16) : Number(name.slice(1));
                return code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff) ? String.fromCodePoint(code) : whole;
            });
    }
    return text.trim().slice(0, 8000).replace(/[\uD800-\uDBFF]$/, "");
}

// The request already selected the family's time zone. Keep those clock fields
// unchanged, including the exclusive end date of an all-day appointment.
function dateLine(name, dateTime, allDay) {
    const m = /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d):(\d\d)/.exec(dateTime);
    if (!m) throw new Error("Invalid Microsoft calendar date");
    const date = m[1] + m[2] + m[3];
    return name + (allDay ? ";VALUE=DATE:" + date : ":" + date + "T" + m[4] + m[5] + m[6]);
}

function block(item, opts, extraLines) {
    const hide = opts.redact && item.sensitivity !== "normal";
    const title = icsText(hide ? opts.privateTitle : item.subject);
    const lines = [
        "BEGIN:VEVENT", "UID:" + icsText(uidOf(item)), "SUMMARY:" + title,
        dateLine("DTSTART", item.start.dateTime, item.isAllDay),
        dateLine("DTEND", item.end.dateTime, item.isAllDay),
    ];
    if (extraLines) lines.push(...extraLines);
    if (!hide) {
        const location = item.location && item.location.displayName;
        const notes = notesOf(item.body);
        if (location) lines.push("LOCATION:" + icsText(location));
        if (notes) lines.push("DESCRIPTION:" + icsText(notes));
        const minutes = item.reminderMinutesBeforeStart;
        if (item.isReminderOn && Number.isInteger(minutes) && minutes >= 0) {
            lines.push("BEGIN:VALARM", "ACTION:DISPLAY", "DESCRIPTION:" + title,
                "TRIGGER:-PT" + minutes + "M", "END:VALARM");
        }
    }
    lines.push("END:VEVENT");
    return lines.join("\r\n");
}

// Read the floating dates produced above. Only the occurrence starts matter
// when comparing a candidate rule with the dates returned by calendarView.
function isoDate(value) {
    return value.slice(0, 4) + "-" + value.slice(4, 6) + "-" + value.slice(6, 8);
}

function expand(ics, opts) {
    let start = "";
    const rule = Object.create(null);
    const excluded = new Set();
    for (const line of ics.split(/\r?\n/)) {
        const idx = line.indexOf(":");
        const value = line.slice(idx + 1);
        if (line.startsWith("DTSTART")) start = value;
        else if (line.startsWith("RRULE:")) {
            for (const pair of value.split(";")) {
                const parts = pair.split("=");
                rule[parts[0]] = parts[1];
            }
        } else if (line.startsWith("EXDATE")) {
            value.split(",").forEach(d => excluded.add(isoDate(d.trim())));
        }
    }
    if (!start) return [];
    const time = start[8] === "T" ? start.slice(9, 11) + ":" + start.slice(11, 13) : "";
    const interval = parseInt(rule.INTERVAL, 10) || 1;
    const count = parseInt(rule.COUNT, 10) || 500;
    const until = rule.UNTIL && isoDate(rule.UNTIL);
    const current = new Date(isoDate(start) + "T00:00:00Z");
    const result = [];
    // Keep in step with expandRecurrence in icsparser.js, including month
    // overflow and the 500 steps counted from DTSTART, even before the window.
    // UTC setters keep the result independent of the server's time zone.
    for (let n = 0; n < 500 && n < count; n++) {
        const date = current.toISOString().slice(0, 10);
        if (date > opts.to || (until && date > until)) break;
        if (date >= opts.from && !excluded.has(date)) result.push({ date, time });
        if (rule.FREQ === "DAILY") current.setUTCDate(current.getUTCDate() + interval);
        else if (rule.FREQ === "WEEKLY") current.setUTCDate(current.getUTCDate() + 7 * interval);
        else if (rule.FREQ === "MONTHLY") current.setUTCMonth(current.getUTCMonth() + interval);
        else if (rule.FREQ === "YEARLY") current.setUTCFullYear(current.getUTCFullYear() + interval);
        else break;
    }
    return result;
}

function seriesDate(item) { return item.start.dateTime.slice(0, 10); }
function seriesTime(item) { return item.isAllDay ? "" : item.start.dateTime.slice(11, 16); }
function seriesDuration(item) {
    // Both endpoints are already in the family's zone. Compare wall-clock durations.
    return Date.parse(item.end.dateTime.slice(0, 19) + "Z") - Date.parse(item.start.dateTime.slice(0, 19) + "Z");
}

function seriesRules(rec, occ, opts) {
    const pattern = rec && rec.pattern;
    const freq = pattern && { daily: "DAILY", weekly: "WEEKLY", absoluteMonthly: "MONTHLY", absoluteYearly: "YEARLY" }[pattern.type];
    if (!freq || !occ.length) return null;
    const first = occ[0], duration = seriesDuration(first);
    if (occ.some(o => o.subject !== first.subject || o.sensitivity !== first.sensitivity ||
        o.isAllDay !== first.isAllDay || seriesDuration(o) !== duration)) return null;

    // The app does not read BYDAY. Anchor each weekday on its own first actual occurrence.
    const groups = new Map();
    for (const o of occ) {
        const key = freq === "WEEKLY" ? new Date(seriesDate(o) + "T00:00:00Z").getUTCDay() : 0;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(o);
    }
    const range = rec.range || {};
    const finite = range.type === "numbered" || (range.type === "endDate" && range.endDate <= opts.to);
    const interval = Number(pattern.interval) || 1;
    if (!Number.isInteger(interval) || interval < 1) return null;
    const rule = "RRULE:FREQ=" + freq + (interval === 1 ? "" : ";INTERVAL=" + interval);
    const blocks = [];
    for (const group of groups.values()) {
        let start = 0;
        while (start < group.length) {
            const base = group[start];
            const slots = expand(block(base, opts, [rule]), opts);
            if (!slots.length) return null;
            // A daily series can span more than the parser's 500 steps. Continue in another block.
            const limit = slots[slots.length - 1].date;
            let end = start;
            while (end < group.length && seriesDate(group[end]) <= limit) end++;
            if (end === start || (end < group.length && slots.length < 500)) return null;
            const dates = new Set(group.slice(start, end).map(seriesDate));
            const until = finite || end < group.length ? seriesDate(group[end - 1]) : "";
            const extra = [rule + (until ? ";UNTIL=" + until.replace(/-/g, "") : "")];
            for (const slot of slots) {
                if (until && slot.date > until) break;
                if (!dates.has(slot.date)) extra.push(dateLine("EXDATE", slot.date + base.start.dateTime.slice(10), base.isAllDay));
            }
            const candidate = block(base, opts, extra);
            const actual = expand(candidate, opts);
            if (actual.length !== end - start || actual.some((o, i) =>
                o.date !== seriesDate(group[start + i]) || o.time !== seriesTime(group[start + i]))) return null;
            blocks.push(candidate);
            start = end;
        }
    }
    return blocks;
}

function seriesEntry(item, opts) {
    const extra = ["X-PINN-SERIES:1"];
    if (item.type === "exception" && item.originalStart) {
        const wall = new Date(opts.toWall(Date.parse(item.originalStart))).toISOString();
        extra.push(dateLine("RECURRENCE-ID", wall, item.isAllDay));
    }
    return block(item, opts, extra);
}

function seriesResource(href, master, instances, opts) {
    const uid = uidOf(master);
    const items = instances.map(o => Object.assign({}, o, {
        iCalUId: uid, singleValueExtendedProperties: [],
        sensitivity: master.sensitivity === "normal" ? o.sensitivity : master.sensitivity,
    })).sort((a, b) => a.start.dateTime < b.start.dateTime ? -1 : a.start.dateTime > b.start.dateTime ? 1 : 0);
    const rules = seriesRules(master.recurrence, items.filter(o => o.type === "occurrence"), opts);
    if (rules) {
        const veventBlocks = rules.concat(items.filter(o => o.type === "exception").map(o => seriesEntry(o, opts)));
        if (veventBlocks.join("\r\n").length <= 58000) return { href, veventBlocks };
    }

    // Keep the nearest future occurrence and its notes. Trim entire entries, including exceptions.
    const next = items.findIndex(o => seriesDate(o) >= opts.today);
    const blocks = items.map((o, i) => seriesEntry(i === next ? o : Object.assign({}, o, { body: null }), opts));
    let size = blocks.reduce((sum, b) => sum + b.length + 2, -2);
    let start = 0, end = items.length;
    while (size > 58000 && start < end && seriesDate(items[start]) < opts.today) size -= blocks[start++].length + 2;
    while (size > 58000 && start < end) size -= blocks[--end].length + 2;
    const result = { href, veventBlocks: blocks.slice(start, end) };
    if (end < items.length && end > start) result.shownUntil = seriesDate(items[end - 1]);
    return result;
}

function toResources(events, view, opts) {
    const groups = new Map();
    for (const item of view) {
        if (item.isCancelled || (item.type !== "occurrence" && item.type !== "exception")) continue;
        if (!groups.has(item.seriesMasterId)) groups.set(item.seriesMasterId, []);
        groups.get(item.seriesMasterId).push(item);
    }
    const resources = [];
    for (const item of events) {
        if (item.isCancelled) continue;
        const href = "/graph/events/" + item.id;
        if (item.type === "singleInstance") resources.push({ href, veventBlocks: [block(item, opts)] });
        if (item.type === "seriesMaster" && groups.has(item.id)) {
            resources.push(seriesResource(href, item, groups.get(item.id), opts));
        }
    }
    return resources;
}

function weekdayOf(date) {
    const days = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];
    return days[new Date(date + "T00:00:00Z").getUTCDay()];
}

// The edit form can only repeat on the weekday, day or month of the start.
function formRule(recurrence) {
    const p = recurrence && recurrence.pattern;
    const r = recurrence && recurrence.range;
    if (!p || !r || !/^\d{4}-\d\d-\d\d$/.test(r.startDate)) return null;
    const interval = Number(p.interval);
    if (!Number.isInteger(interval) || interval < 1) return null;
    const rule = { repeat: "daily", repeatInterval: interval, repeatEnd: "never" };
    if (p.type === "weekly") {
        if (!p.daysOfWeek || p.daysOfWeek.length !== 1 || p.daysOfWeek[0] !== weekdayOf(r.startDate)) return null;
        rule.repeat = "weekly";
    } else if (p.type === "absoluteMonthly" || p.type === "absoluteYearly") {
        if (p.dayOfMonth !== Number(r.startDate.slice(8))) return null;
        if (p.type === "absoluteYearly" && p.month !== Number(r.startDate.slice(5, 7))) return null;
        rule.repeat = p.type === "absoluteMonthly" ? "monthly" : "yearly";
    } else if (p.type !== "daily") return null;
    if (r.type === "numbered") {
        if (!Number.isInteger(r.numberOfOccurrences) || r.numberOfOccurrences < 1) return null;
        rule.repeatEnd = "count";
        rule.repeatCount = r.numberOfOccurrences;
    } else if (r.type === "endDate") {
        if (!/^\d{4}-\d\d-\d\d$/.test(r.endDate)) return null;
        rule.repeatEnd = "until";
        rule.repeatUntil = r.endDate;
    } else if (r.type !== "noEnd") return null;
    return rule;
}

function refusal(item, shared) {
    if ((item.attendees && item.attendees.length) || item.isOrganizer === false) return "meeting";
    if (shared && item.sensitivity !== "normal") return "private";
    if (item.type === "occurrence" || item.type === "exception") return "series";
    if (item.type === "seriesMaster" && !formRule(item.recurrence)) return "series";
    return "";
}

function masterBlock(item, opts) {
    const rule = formRule(item.recurrence);
    if (!rule) return block(item, opts);
    let line = "RRULE:FREQ=" + rule.repeat.toUpperCase();
    if (rule.repeatInterval > 1) line += ";INTERVAL=" + rule.repeatInterval;
    if (rule.repeatCount) line += ";COUNT=" + rule.repeatCount;
    if (rule.repeatUntil) line += ";UNTIL=" + rule.repeatUntil.replace(/-/g, "");
    return block(item, opts, [line]);
}

function graphRecurrence(ev) {
    const pattern = { type: "daily", interval: Number(ev.repeatInterval) || 1 };
    if (ev.repeat === "weekly") {
        pattern.type = "weekly";
        pattern.firstDayOfWeek = "monday";
        pattern.daysOfWeek = [weekdayOf(ev.startDate)];
    } else if (ev.repeat === "monthly" || ev.repeat === "yearly") {
        pattern.type = ev.repeat === "monthly" ? "absoluteMonthly" : "absoluteYearly";
        pattern.dayOfMonth = Number(ev.startDate.slice(8));
        if (ev.repeat === "yearly") pattern.month = Number(ev.startDate.slice(5, 7));
    } else if (ev.repeat !== "daily") return null;
    const range = { type: "noEnd", startDate: ev.startDate };
    if (ev.repeatEnd === "count") {
        range.type = "numbered";
        range.numberOfOccurrences = Number(ev.repeatCount);
    } else if (ev.repeatEnd === "until") {
        range.type = "endDate";
        range.endDate = ev.repeatUntil;
    }
    return { pattern, range };
}

function toGraph(ev, zone, uid) {
    const allDay = !!ev.allDay;
    let end = ev.endDate || ev.startDate;
    if (allDay) {
        const exclusive = new Date(end + "T00:00:00Z");
        exclusive.setUTCDate(exclusive.getUTCDate() + 1);
        end = exclusive.toISOString().slice(0, 10);
    }
    const stamp = (date, time) => ({ dateTime: date + "T" + (allDay ? "00:00" : time) + ":00", timeZone: zone });
    const data = {
        subject: String(ev.title || ""),
        start: stamp(ev.startDate, ev.startTime),
        end: stamp(end, ev.endTime),
        isAllDay: allDay,
        location: { displayName: String(ev.location || "") },
        body: { contentType: "text", content: [ev.notes, ev.url].filter(Boolean).join("\n") },
        isReminderOn: ev.alert != null && ev.alert !== "" && ev.alert !== "none",
    };
    if (data.isReminderOn) data.reminderMinutesBeforeStart = Number(ev.alert);
    const recurrence = graphRecurrence(ev);
    if (recurrence) data.recurrence = recurrence;
    if (uid) {
        data.transactionId = uid;
        data.singleValueExtendedProperties = [{ id: PROP, value: uid }];
    }
    return data;
}

// The browser's unescapeICSText turns line breaks into spaces. Compare with
// exactly what the form displayed so a title edit preserves the original body.
function formText(value) {
    return icsText(value).trimEnd().replace(/\\n/gi, " ").replace(/\\,/g, ",").replace(/\\;/g, ";").replace(/\\\\/g, "\\");
}

function patchFor(item, ev, zone, opts) {
    const data = toGraph(ev, zone);
    const patch = {};
    const changedText = (value, original) => value.trim() !== formText(original).trim();
    if (changedText(data.subject, item.subject)) patch.subject = data.subject;
    if (changedText(data.location.displayName, item.location && item.location.displayName)) patch.location = data.location;
    if (changedText(data.body.content, notesOf(item.body))) patch.body = data.body;
    if (data.isAllDay !== !!item.isAllDay) patch.isAllDay = data.isAllDay;
    const precision = data.isAllDay ? 10 : 16;
    for (const field of ["start", "end"]) {
        if (patch.isAllDay !== undefined || data[field].dateTime.slice(0, precision) !== item[field].dateTime.slice(0, precision)) {
            patch[field] = data[field];
        }
    }
    // A custom interval unavailable in the dropdown leaves the selection empty.
    if (ev.alert !== "" && data.isReminderOn !== !!item.isReminderOn) patch.isReminderOn = data.isReminderOn;
    if (data.isReminderOn && data.reminderMinutesBeforeStart !== item.reminderMinutesBeforeStart) {
        patch.reminderMinutesBeforeStart = data.reminderMinutesBeforeStart;
    }
    // Graph includes many default fields. Compare just the editable part of
    // the rule, including the anchor date when the user moved the whole series.
    const changed = JSON.stringify(formRule(item.recurrence)) !== JSON.stringify(formRule(data.recurrence));
    if (changed || (data.recurrence && ev.startDate !== item.start.dateTime.slice(0, 10))) {
        patch.recurrence = data.recurrence || null;
    }
    return patch;
}

module.exports = { PROP, uidOf, block, expand, toResources, refusal, formRule, masterBlock, toGraph, patchFor };
