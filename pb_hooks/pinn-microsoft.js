// Personal Outlook.com and work calendars share a client registration, but never a token.
const KINDS = ["microsoft", "m365"];
const CLIENT = "microsoft_client";
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = "offline_access User.Read Calendars.ReadWrite";
const UUID = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/i;
const STATE_PREFIX = "pinnMicrosoftState:";
const STATE_TTL = 15 * 60 * 1000;

function isMicrosoft(kind) { return KINDS.indexOf(kind) !== -1; }
function accounts() { return require(`${__hooks}/pinn-calendar-accounts.js`); }
function apple() { return require(`${__hooks}/pinn-apple.js`); }
function srvMsg(key, vals) { return require(`${__hooks}/pinn-messages.js`).msg(key, vals); }
function env(name) { return String($os.getenv(name) || "").trim(); }
function form(params) {
    return Object.keys(params).map(k => encodeURIComponent(k) + "=" + encodeURIComponent(params[k])).join("&");
}
function json(res) {
    try { return JSON.parse(res.raw || "") || {}; } catch (e) { /* already parsed */ }
    try { return res.json || {}; } catch (e) { return {}; }
}
function authError(key, code, detail) {
    const err = new Error(srvMsg(key, { error: detail || "OAuth" }));
    err.code = code || key;
    err.microsoftMessage = true;
    return err;
}
// Return only local messages and fixed diagnostics. Provider responses may contain private data.
function safeMessage(error) {
    return error && error.microsoftMessage ? error.message : srvMsg("srv.msLoginFailed", { error: "OAuth" });
}
function providerError(body, status) {
    const code = String(body.error || "");
    if (code === "consent_required" || /AADSTS(?:65001|90094)\b/.test(code + " " + String(body.error_description || ""))) {
        return authError("srv.msAdminConsent", "consent_required");
    }
    if (code === "invalid_grant" || code === "interaction_required") return authError("srv.msSignInAgain", code);
    if (code === "invalid_client") return authError("srv.msSecretInvalid", code);
    if (code === "access_denied") return authError("srv.msAllowCalendar", code);
    return authError("srv.msLoginFailed", "login_failed", status ? "HTTP " + status : "OAuth");
}

function ensureClientCollection() {
    let col = null;
    try { col = $app.findCollectionByNameOrId(CLIENT); } catch (e) { /* first start */ }
    if (!col) {
        col = new Collection({
            name: CLIENT, type: "base",
            listRule: null, viewRule: null, createRule: null, updateRule: null, deleteRule: null,
            fields: [
                { name: "client_id", type: "text", max: 36, hidden: true },
                { name: "secret", type: "text", max: 2000, hidden: true },
                { name: "expires", type: "text", max: 10, hidden: true },
            ],
        });
        $app.save(col);
        return col;
    }
    let changed = false;
    ["listRule", "viewRule", "createRule", "updateRule", "deleteRule"].forEach(k => {
        if (col[k] != null) { col[k] = null; changed = true; }
    });
    if (changed) $app.save(col);
    return col;
}
function clientRecord() {
    try { return $app.findFirstRecordByFilter(CLIENT, "id != ''"); } catch (e) { return null; }
}
function client() {
    let id = env("PINN_MICROSOFT_CLIENT_ID"), secret = env("PINN_MICROSOFT_CLIENT_SECRET");
    let source = id || secret ? "env" : "", expires = "";
    if (!source) {
        const rec = clientRecord();
        if (rec) {
            source = "app";
            id = rec.getString("client_id");
            expires = rec.getString("expires");
            let result;
            try { result = apple().decrypt(rec.getString("secret")); } catch (e) { /* needs replacement */ }
            if (result && result.text) {
                secret = result.text;
                if (!result.current) {
                    try { rec.set("secret", apple().encrypt(secret)); $app.save(rec); } catch (e) { /* retry later */ }
                }
            }
        }
    }
    const tenant = env("PINN_MICROSOFT_TENANT") || "organizations";
    const validTenant = tenant === "organizations" || UUID.test(tenant) || /^(?:[a-z0-9][a-z0-9-]*\.)+[a-z]{2,}$/i.test(tenant);
    return { id, secret, source, expires, tenant, available: !!(UUID.test(id) && secret && validTenant) };
}
function isAvailable() { return client().available; }
function redirectUri(origin) {
    const base = (env("PINN_ADRESSE") || String(origin || "").trim()).replace(/\/+$/, "");
    if (!/^https?:\/\/[a-z\d.-]+(?::\d+)?$/i.test(base)) throw authError("srv.pinnAddressUnknown");
    if (!/^https:\/\//i.test(base) && !/^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/i.test(base)) throw authError("srv.msHttpsOnly");
    return base + "/api/pinn/microsoft/callback";
}
function clientInfo(isAdmin, origin) {
    const c = client();
    let uri = "";
    try { uri = redirectUri(origin); } catch (e) { /* sign-in reports the reason */ }
    return {
        source: c.source, canSetUp: !!isAdmin && c.source !== "env", redirectUri: uri, expires: c.expires,
        expiresSoon: !!c.expires && Date.parse(c.expires) <= Date.now() + 30 * 86400000,
    };
}
function saveClient(idRaw, secretRaw, expiresRaw) {
    if (env("PINN_MICROSOFT_CLIENT_ID") || env("PINN_MICROSOFT_CLIENT_SECRET")) throw authError("srv.notAllowed");
    const id = String(idRaw || "").trim(), secret = String(secretRaw || "").trim(), expires = String(expiresRaw || "").trim();
    if (!UUID.test(id) || !secret || secret.length > 1000 || !/^\d{4}-\d{2}-\d{2}$/.test(expires) ||
        !isFinite(Date.parse(expires)) || new Date(expires).toISOString().slice(0, 10) !== expires ||
        expires < new Date().toISOString().slice(0, 10)) throw authError("srv.msClientInvalid");
    const col = ensureClientCollection();
    const rec = clientRecord() || new Record(col);
    rec.set("client_id", id);
    rec.set("secret", apple().encrypt(secret));
    rec.set("expires", expires);
    $app.save(rec);
}

// PocketBase returns a hexadecimal digest. PKCE encodes the 32 digest bytes without padding.
function challenge(verifier) {
    const hex = $security.sha256(verifier);
    const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
    let out = "", bits = 0, value = 0;
    for (let i = 0; i < hex.length; i++) {
        value = (value << 4) | parseInt(hex.charAt(i), 16);
        bits += 4;
        if (bits >= 6) { bits -= 6; out += alphabet.charAt((value >> bits) & 63); }
    }
    return bits ? out + alphabet.charAt((value << (6 - bits)) & 63) : out;
}
function endpoint(c, kind) {
    if (!isMicrosoft(kind)) throw authError("srv.unknownAccountKind");
    if (!c.available) throw authError("srv.msNotSetUp");
    return "https://login.microsoftonline.com/" + (kind === "microsoft" ? "consumers" : c.tenant) + "/oauth2/v2.0/";
}
function startAuth(kind, familyId, userId, origin) {
    const c = client(), url = endpoint(c, kind) + "authorize?";
    if (![familyId, userId].every(id => /^[a-z0-9]{15}$/.test(id))) throw authError("srv.invalidProfile");
    const uri = redirectUri(origin), state = $security.randomString(40), verifier = $security.randomString(64);
    $app.store().set(STATE_PREFIX + state, { kind, familyId, userId, redirectUri: uri, verifier, ts: Date.now() });
    return url + form({
        client_id: c.id, redirect_uri: uri, response_type: "code", scope: SCOPES, prompt: "select_account",
        state, code_challenge_method: "S256", code_challenge: challenge(verifier),
    });
}
function authRequest(opts) {
    let res;
    try { res = $http.send(Object.assign({ timeout: 30 }, opts)); }
    catch (e) { throw authError("srv.msLoginFailed", "network", "HTTP"); }
    const body = json(res);
    if (res.statusCode !== 200 || body.error) throw providerError(body, res.statusCode);
    return body;
}
function exchange(kind, params) {
    const c = client();
    const data = authRequest({
        url: endpoint(c, kind) + "token", method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: form(Object.assign({ client_id: c.id, client_secret: c.secret, scope: SCOPES }, params)),
    });
    if (!data.access_token) throw authError("srv.msSignInAgain");
    const initial = params.grant_type === "authorization_code";
    if ((initial && !data.refresh_token) ||
        ((initial || data.scope) && String(data.scope || "").split(/\s+/).indexOf("Calendars.ReadWrite") < 0)) {
        throw authError("srv.msAllowCalendar");
    }
    return { token: String(data.access_token), ttlMs: (parseInt(data.expires_in, 10) || 3600) * 1000, refreshToken: String(data.refresh_token || "") };
}
function refresh(kind, refreshToken) {
    return exchange(kind, { grant_type: "refresh_token", refresh_token: refreshToken });
}
function finishAuth(state, code, query) {
    const key = STATE_PREFIX + String(state || "");
    const st = state ? $app.store().get(key) : null;
    if (st) $app.store().remove(key);
    if (!st || !isMicrosoft(st.kind) || Date.now() - st.ts >= STATE_TTL) throw authError("srv.msSignInExpired");
    try {
        if (query && query.error) throw providerError(query);
        if (!code) throw authError("srv.msSignInExpired");
        const profile = $app.findRecordById("profiles", st.userId);
        if (!profile || profile.getString("family") !== st.familyId || profile.getString("role") === "guest") {
            throw authError("srv.invalidProfile");
        }
        const result = exchange(st.kind, {
            grant_type: "authorization_code", code: String(code), redirect_uri: st.redirectUri, code_verifier: st.verifier,
        });
        const me = authRequest({
            url: GRAPH + "/me?$select=mail,userPrincipalName", method: "GET",
            headers: { Authorization: "Bearer " + result.token, Prefer: 'IdType="ImmutableId"' },
        });
        const name = me.mail || me.userPrincipalName;
        if (!name) throw authError("srv.msNoAccount");
        accounts().saveMicrosoft(st.userId, st.kind, name, result.refreshToken, result.token, result.ttlMs);
        return { userId: st.userId, familyId: st.familyId, kind: st.kind, account: name };
    } catch (e) {
        const err = e.microsoftMessage ? e : authError("srv.msLoginFailed");
        err.kind = st.kind;
        throw err;
    }
}

module.exports = {
    KINDS, isMicrosoft, isAvailable, clientInfo, saveClient, ensureClientCollection,
    startAuth, finishAuth, refresh, safeMessage,
};

const WRITES = true;
function msError(key, params) { return new Error(srvMsg(key, params)); }

function request(userId, kind, method, path, body, prefer, extraHeaders) {
    const url = path.startsWith("/") ? GRAPH + path : path;
    if (!url.startsWith(GRAPH + "/") || /[\s\\#]/.test(url)) throw msError("srv.msBusy");
    const key = "msRetry:" + userId + ":" + kind;
    if (Number($app.store().get(key)) > Date.now()) throw msError("srv.msBusy");
    for (let attempt = 0; attempt < 2; attempt++) {
        const token = accounts().microsoftToken(userId, kind, attempt === 1);
        const headers = Object.assign({}, extraHeaders, {
            Authorization: "Bearer " + token,
            Prefer: 'IdType="ImmutableId"' + (prefer ? ", " + prefer : ""),
        });
        const options = { method, url, headers, timeout: 30 };
        if (body != null) {
            headers["Content-Type"] = "application/json";
            options.body = JSON.stringify(body);
        }
        let res;
        try { res = $http.send(options); } catch (e) { throw msError("srv.msBusy"); }
        const status = res.statusCode;
        if (status === 401 && !attempt) continue;
        if (status >= 200 && status < 300) return status === 204 ? {} : json(res);
        if (status === 429 || status === 503) {
            const h = res.headers || {};
            const retry = String(h["Retry-After"] || h["retry-after"] || "60");
            const until = /^\d+$/.test(retry) ? Date.now() + Number(retry) * 1000 : Date.parse(retry);
            $app.store().set(key, until || Date.now() + 60000);
        }
        const err = msError(status === 401 ? "srv.msSignInAgain" : "srv.msBusy");
        err.status = status;
        throw err;
    }
}

function pages(userId, kind, path, prefer) {
    const items = [], visited = new Set();
    while (path) {
        if (visited.has(path)) throw msError("srv.msBusy");
        visited.add(path);
        const page = request(userId, kind, "GET", path, null, prefer);
        if (!page || !Array.isArray(page.value)) throw msError("srv.msBusy");
        page.value.forEach(item => items.push(item));
        path = page["@odata.nextLink"];
        if (path && !String(path).startsWith(GRAPH + "/")) throw msError("srv.msBusy");
    }
    return items;
}

function graphPath(href, collection) {
    const prefix = "/graph/" + collection + "/";
    const id = href.slice(prefix.length);
    if (!href.startsWith(prefix) || !id || id === "." || id === "..") throw msError("srv.msBusy");
    return "/me/" + collection + "/" + encodeURIComponent(id);
}
function calendarPath(href) { return graphPath(href, "calendars"); }
function eventPath(href, opts) {
    // Immutable IDs survive a move. A stale mirror must not grant access outside the selected calendar.
    return calendarPath(opts.calendarHref) + graphPath(href, "events").slice(3);
}

function graphOptions(acc) {
    const clock = require(`${__hooks}/pinn-time.js`).clockOfFamily(acc.view.familyId);
    const now = clock.wall();
    const day = (years, delta) => new Date(Date.UTC(now.y + years, now.m, now.d + delta)).toISOString().slice(0, 10);
    const instant = (years, delta) => new Date(clock.toUtc(now.y + years, now.m, now.d + delta, 0)).toISOString();
    if (!/^[A-Za-z0-9_+./-]+$/.test(clock.zone)) throw msError("srv.msBusy");
    return {
        calendarHref: acc.calendarHref, from: day(-1, 0), to: day(2, 0), today: now.iso, zone: clock.zone,
        start: instant(-1, 0), end: instant(2, 1),
        prefer: 'outlook.timezone="' + clock.zone + '", outlook.body-content-type="text"',
        toWall: ms => ms + clock.offsetMs(ms), redact: acc.view.shared, privateTitle: srvMsg("srv.privateEvent"),
    };
}

function writeAdapter(userId, kind) {
    const convert = require(`${__hooks}/pinn-microsoft-events.js`);
    const expand = "$expand=" + encodeURIComponent("singleValueExtendedProperties($filter=id eq '" + convert.PROP + "')");

    // The local mirror may predate a new attendee or a change to private.
    // Pin each write to the version that passed the live checks.
    function live(href, opts, allowMissing) {
        const path = eventPath(href, opts);
        let item;
        try { item = request(userId, kind, "GET", path + "?" + expand, null, opts.prefer); }
        catch (err) {
            if (allowMissing && err.status === 404) return null;
            throw err;
        }
        const reason = convert.refusal(item, opts.redact);
        if (reason) {
            const key = { meeting: "srv.msMeeting", private: "srv.msPrivate", series: "srv.msSeries" }[reason];
            const err = msError(key);
            err.pinnCode = "event_" + reason;
            throw err;
        }
        // An exception can have its own attendees. Refuse changes to the whole series
        // unless Graph confirms that there are no exceptions on this version.
        if (item.type === "seriesMaster") {
            const details = request(userId, kind, "GET", path + "?$select=id,exceptionOccurrences&$expand=exceptionOccurrences", null, opts.prefer);
            if (!Array.isArray(details.exceptionOccurrences) || details.exceptionOccurrences.length ||
                details["exceptionOccurrences@odata.nextLink"] || details["@odata.etag"] !== item["@odata.etag"]) {
                const err = msError("srv.msSeries");
                err.pinnCode = "event_series";
                throw err;
            }
        }
        const tag = item["@odata.etag"];
        if (!Array.isArray(item.attendees) || typeof tag !== "string" || !tag || tag === "*") throw msError("srv.msBusy");
        return { path, item, headers: { "If-Match": tag } };
    }

    function send(method, path, body, opts, headers) {
        try {
            return request(userId, kind, method, path, body, opts.prefer, headers);
        } catch (e) {
            if (method === "DELETE" && e.status === 404) return {};
            if (!e.status || [401, 429, 503].includes(e.status)) throw e;
            const key = { POST: "srv.createInFailed", PATCH: "srv.updateInFailed", DELETE: "srv.deleteInFailed" }[method];
            throw msError(key, { provider: accounts().label(kind), status: e.status });
        }
    }

    return {
        create(acc, cal, uid, ev) {
            const opts = graphOptions(acc);
            const path = calendarPath(cal.href) + "/events";
            // A previous POST can have succeeded even when its reply was lost.
            // Graph matches property values case-insensitively. Check the exact UID here.
            const filter = "singleValueExtendedProperties/any(p:p/id eq '" + convert.PROP +
                "' and p/value eq '" + uid.replace(/'/g, "''") + "')";
            const found = pages(userId, kind, path + "?$filter=" + encodeURIComponent(filter) + "&" + expand, opts.prefer);
            for (let item of found) {
                if (!item.id) throw msError("srv.msBusy");
                const href = "/graph/events/" + item.id;
                if (!item.singleValueExtendedProperties) {
                    item = request(userId, kind, "GET", eventPath(href, opts) + "?" + expand, null, opts.prefer);
                }
                const prop = (item.singleValueExtendedProperties || []).find(p => p.id === convert.PROP);
                if (!prop) throw msError("srv.msBusy");
                if (prop.value === uid) {
                    const current = live(href, opts);
                    acc.recoveredBlock = convert.masterBlock(current.item, opts);
                    return href;
                }
            }
            const created = send("POST", path, convert.toGraph(ev, opts.zone, uid), opts);
            if (!created.id) throw msError("srv.msBusy");
            return "/graph/events/" + created.id;
        },
        update(acc, cal, href, uid, ev) {
            const opts = graphOptions(acc);
            const current = live(href, opts);
            const patch = convert.patchFor(current.item, ev, opts.zone, opts);
            if (Object.keys(patch).length) send("PATCH", current.path, patch, opts, current.headers);
            return true;
        },
        remove(acc, href, keep) {
            const opts = graphOptions(acc);
            const current = live(href, opts, true);
            if (!current) return true;
            if (keep) keep.ics = convert.masterBlock(current.item, opts);
            send("DELETE", current.path, null, opts, current.headers);
            return true;
        },
        raw(acc, href) {
            const opts = graphOptions(acc);
            return convert.masterBlock(live(href, opts).item, opts);
        },
    };
}

function adapterFor(userId, kind) {
    return {
        ...writeAdapter(userId, kind),
        download(acc, href) {
            const opts = graphOptions(acc);
            const convert = require(`${__hooks}/pinn-microsoft-events.js`);
            const base = calendarPath(href);
            const expand = "&$expand=" + encodeURIComponent("singleValueExtendedProperties($filter=id eq '" + convert.PROP + "')");
            const list = suffix => pages(userId, kind, base + suffix, opts.prefer);
            const events = list("/events?$top=100" + expand);
            const view = list("/calendarView?startDateTime=" + opts.start + "&endDateTime=" + opts.end + "&$top=100" + expand);
            return convert.toResources(events, view, opts);
        },
    };
}

function account(userId, kind) {
    const calendars = pages(userId, kind, "/me/calendars?$select=id,name,canEdit").map(c => ({
        id: c.id, href: "/graph/calendars/" + c.id, name: c.name, writable: WRITES && !!c.canEdit,
    }));
    return { kind, calendars, adapter: adapterFor(userId, kind) };
}

Object.assign(module.exports, { account, adapterFor, request, pages, WRITES });
