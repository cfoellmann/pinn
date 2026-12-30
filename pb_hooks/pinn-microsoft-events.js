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

module.exports = { PROP, uidOf, block };
