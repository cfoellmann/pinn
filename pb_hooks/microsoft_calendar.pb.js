// The callback needs both one-time state and proof from the browser that started this sign-in.
routerAdd("POST", "/api/pinn/calendar/accounts/microsoft/start", (e) => {
    const lib = require(`${__hooks}/pinn-users.js`);
    const ms = require(`${__hooks}/pinn-microsoft.js`);
    e.response.header().set("Cache-Control", "no-store");
    if (lib.isGuest(e)) return e.json(403, { error: require(`${__hooks}/pinn-messages.js`).msg("srv.guestsNoAccounts") });
    try {
        const body = require(`${__hooks}/pinn-routes.js`).input(e);
        const url = ms.startAuth(body.kind, lib.familyOf(e), e.auth.id, body.origin);
        const state = /[?&]state=([a-zA-Z0-9]{40})(?:&|$)/.exec(url)[1];
        const key = "pinnMicrosoftState:" + state;
        const entry = $app.store().get(key);
        const proof = $security.randomString(48);
        entry.browser = $security.sha256(proof);
        $app.store().set(key, entry);
        const secure = /^https:/i.test(entry.redirectUri) ? "; Secure" : "";
        e.response.header().add("Set-Cookie", "pinn_ms_" + state + "=" + proof +
            "; Path=/api/pinn/microsoft/callback; HttpOnly; SameSite=Lax; Max-Age=900" + secure);
        return e.json(200, { url });
    } catch (err) {
        return e.json(400, { error: ms.safeMessage(err) });
    }
}, $apis.requireAuth("profiles"));

routerAdd("POST", "/api/pinn/calendar/accounts/microsoft-client", (e) => {
    const lib = require(`${__hooks}/pinn-users.js`);
    const ms = require(`${__hooks}/pinn-microsoft.js`);
    e.response.header().set("Cache-Control", "no-store");
    if (!lib.isAdmin(e)) return e.json(403, { error: require(`${__hooks}/pinn-messages.js`).msg("srv.notAllowed") });
    try {
        const body = require(`${__hooks}/pinn-routes.js`).input(e);
        ms.saveClient(body.clientId, body.clientSecret, body.expires);
        return e.json(200, { accounts: require(`${__hooks}/pinn-calendars.js`).accountStatus(e, body.origin) });
    } catch (err) {
        return e.json(400, { error: ms.safeMessage(err) });
    }
}, $apis.requireAuth("profiles"));

routerAdd("GET", "/api/pinn/microsoft/callback", (e) => {
    const ms = require(`${__hooks}/pinn-microsoft.js`);
    e.response.header().set("Cache-Control", "no-store");
    e.response.header().set("Referrer-Policy", "no-referrer");
    let result;
    try {
        const q = e.requestInfo().query || {};
        const state = String(q.state || "");
        const name = "pinn_ms_" + state;
        let accepted = false, secure = "";
        if (/^[a-zA-Z0-9]{40}$/.test(state)) {
            const cookies = String(e.request.header.get("Cookie") || "").split(";").map(s => s.trim());
            const raw = cookies.find(s => s.startsWith(name + "=")) || "";
            const proof = $security.sha256(raw.slice(name.length + 1));
            const key = "pinnMicrosoftState:" + state;
            const store = $app.store();
            if (raw && store.get(key)) {
                // Claim once under the store lock. Another callback cannot reuse this proof.
                store.setFunc(key, entry => {
                    if (entry && entry.browser === proof) {
                        accepted = true;
                        secure = /^https:/i.test(entry.redirectUri) ? "; Secure" : "";
                        entry.browser = "";
                    }
                    return entry;
                });
            }
        }
        if (!accepted) {
            const reason = require(`${__hooks}/pinn-messages.js`).msg("srv.msSignInExpired");
            return e.redirect(303, "/?microsoft=error&kind=microsoft&reason=" + encodeURIComponent(reason));
        }
        e.response.header().add("Set-Cookie", name + "=; Path=/api/pinn/microsoft/callback; HttpOnly; SameSite=Lax; Max-Age=0" + secure);
        result = ms.finishAuth(q.state, q.code, q);
    } catch (err) {
        const kind = ms.isMicrosoft(err.kind) ? err.kind : "microsoft";
        return e.redirect(303, "/?microsoft=error&kind=" + kind + "&reason=" + encodeURIComponent(ms.safeMessage(err)));
    }
    try { require(`${__hooks}/pinn-calendars.js`).syncLinkedForUser(result.userId, result.kind); } catch (err) { /* next sync */ }
    return e.redirect(303, "/?microsoft=connected&kind=" + result.kind);
});
