/* contact.js — Feedback / Contact page (works without a server: Formspree or EmailJS) */
(function () {
  NAV.push(["contact", "contact"]);
  Object.assign(T.en, {
    contact: "Contact", ct_title: "Feedback & Contact", ct_sub: "Found a mistake, have a suggestion, or want a topic added? Write to me. I read every message.",
    ct_name: "Your name", ct_email: "Your email", ct_type: "Message type", ct_msg: "Your message", ct_send: "Send message", ct_sending: "Sending…",
    ct_t1: "Feedback", ct_t2: "Suggestion", ct_t3: "Report a mistake", ct_t4: "Question",
    ct_v_name: "Please enter your name (2 to 60 letters, no < or >).", ct_v_email: "Please enter a valid email, like name@example.com.",
    ct_v_msg: "Please write at least 10 characters.", ct_v_msg2: "Please keep the message under 1000 characters.",
    ct_ok: "Thank you! Your message was sent.", ct_err: "Sorry, the message could not be sent. Please try again in a moment.",
    ct_wait: "Please wait a few seconds and press Send again.", ct_cool: "You already sent a message a moment ago. Please try again in a minute.",
    ct_unc: "This form is not connected yet. The site owner must add a Formspree or EmailJS key in config.js.",
    ct_priv: "Your name, email and message are sent only to the site owner, only to answer you. Nothing is stored in this browser."
  });
  Object.assign(T.hi, {
    contact: "संपर्क", ct_title: "सुझाव और संपर्क", ct_sub: "कोई गलती मिली, कोई सुझाव है, या कोई टॉपिक जुड़वाना है? मुझे लिखें। मैं हर संदेश पढ़ता/पढ़ती हूँ।",
    ct_name: "आपका नाम", ct_email: "आपका ईमेल", ct_type: "संदेश का प्रकार", ct_msg: "आपका संदेश", ct_send: "संदेश भेजें", ct_sending: "भेजा जा रहा है…",
    ct_t1: "फ़ीडबैक", ct_t2: "सुझाव", ct_t3: "गलती बताएँ", ct_t4: "सवाल",
    ct_v_name: "कृपया अपना नाम लिखें (2 से 60 अक्षर, < या > नहीं)।", ct_v_email: "कृपया सही ईमेल लिखें, जैसे name@example.com।",
    ct_v_msg: "कृपया कम से कम 10 अक्षर लिखें।", ct_v_msg2: "कृपया संदेश 1000 अक्षरों से छोटा रखें।",
    ct_ok: "धन्यवाद! आपका संदेश भेज दिया गया।", ct_err: "माफ़ करें, संदेश नहीं भेजा जा सका। कृपया थोड़ी देर बाद फिर कोशिश करें।",
    ct_wait: "कृपया कुछ सेकंड रुककर फिर Send दबाएँ।", ct_cool: "आप अभी-अभी संदेश भेज चुके हैं। कृपया एक मिनट बाद फिर कोशिश करें।",
    ct_unc: "यह फ़ॉर्म अभी जुड़ा नहीं है। साइट मालिक को config.js में Formspree या EmailJS की key डालनी होगी।",
    ct_priv: "आपका नाम, ईमेल और संदेश सिर्फ़ साइट मालिक को, सिर्फ़ आपको जवाब देने के लिए भेजा जाता है। इस ब्राउज़र में कुछ सेव नहीं होता।"
  });

  const cfg = () => window.SITE_CONFIG || {};
  const $ = id => document.getElementById(id);
  let startedAt = Date.now();

  const RULES = {
    name:    v => v.length < 2 || v.length > 60 || /[<>]/.test(v) ? "ct_v_name" : "",
    email:   v => v.length > 254 || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v) ? "ct_v_email" : "",
    message: v => v.length < 10 ? "ct_v_msg" : v.length > 1000 ? "ct_v_msg2" : ""
  };
  const clean = s => String(s || "").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "").trim();

  function field(id, label, control, extra) {
    return '<div class="fld"><label for="cf-' + id + '">' + t(label) + ' <span aria-hidden="true">*</span></label>' + control +
      (extra || "") + '<p class="ferr" id="cf-' + id + '-e"></p></div>';
  }
  V.contact = function () {
    startedAt = Date.now();
    return '<section class="cform card"><h2>' + t("ct_title") + '</h2><p class="mut">' + t("ct_sub") + '</p>' +
      '<form id="cf" novalidate>' +
      field("name", "ct_name", '<input id="cf-name" name="name" type="text" maxlength="60" autocomplete="name" required aria-describedby="cf-name-e">') +
      field("email", "ct_email", '<input id="cf-email" name="email" type="email" maxlength="254" autocomplete="email" inputmode="email" required aria-describedby="cf-email-e">') +
      '<div class="fld"><label for="cf-type">' + t("ct_type") + '</label><select id="cf-type" name="type">' +
      ["ct_t1", "ct_t2", "ct_t3", "ct_t4"].map(k => '<option>' + t(k) + '</option>').join("") + '</select></div>' +
      field("message", "ct_msg", '<textarea id="cf-message" name="message" rows="6" maxlength="1000" required aria-describedby="cf-message-e cf-count"></textarea>',
        '<p class="cnt" id="cf-count" aria-live="off">0 / 1000</p>') +
      '<div class="hp" aria-hidden="true"><label>Website <input type="text" name="website" tabindex="-1" autocomplete="off"></label></div>' +
      '<button class="p" type="submit" id="cf-send">' + t("ct_send") + '</button>' +
      '<p id="cf-status" role="status" aria-live="polite"></p>' +
      '<p class="mut small">' + t("ct_priv") + '</p></form></section>';
  };

  function validateOne(name) {
    const el = $("cf-" + name); if (!el) return "";
    const key = RULES[name](clean(el.value)), box = $("cf-" + name + "-e");
    box.textContent = key ? t(key) : "";
    el.setAttribute("aria-invalid", key ? "true" : "false");
    return key;
  }
  function setStatus(text, cls) { const s = $("cf-status"); s.textContent = text; s.className = cls || ""; }

  const okFormspree = u => /^https:\/\/formspree\.io\/f\/[A-Za-z0-9]{4,}$/.test(u || "");
  function configured(c) {
    return c.provider === "emailjs" ? !!(c.emailjs && c.emailjs.serviceId && c.emailjs.templateId && c.emailjs.publicKey)
                                    : okFormspree(c.formspree && c.formspree.endpoint);
  }
  async function send(c, d) {
    const ac = new AbortController(), timer = setTimeout(() => ac.abort(), 12000);
    try {
      let res;
      if (c.provider === "emailjs") {
        res = await fetch("https://api.emailjs.com/api/v1.0/email/send", {
          method: "POST", headers: { "Content-Type": "application/json" }, signal: ac.signal,
          body: JSON.stringify({ service_id: c.emailjs.serviceId, template_id: c.emailjs.templateId, user_id: c.emailjs.publicKey,
            template_params: { from_name: d.name, reply_to: d.email, type: d.type, message: d.message } })
        });
      } else {
        const f = new FormData();
        f.append("name", d.name); f.append("email", d.email); f.append("type", d.type); f.append("message", d.message);
        f.append("_subject", "Learn Excel with Anshu: " + d.type); f.append("_gotcha", "");
        res = await fetch(c.formspree.endpoint, { method: "POST", body: f, headers: { Accept: "application/json" }, signal: ac.signal });
      }
      if (!res.ok) throw new Error("HTTP " + res.status);
    } finally { clearTimeout(timer); }
  }

  async function submit(form) {
    const c = cfg(), btn = $("cf-send");
    const data = { name: clean($("cf-name").value), email: clean($("cf-email").value), type: clean($("cf-type").value), message: clean($("cf-message").value) };
    const bad = ["name", "email", "message"].filter(k => validateOne(k));
    if (bad.length) { setStatus("", ""); $("cf-" + bad[0]).focus(); return; }
    if (form.elements.website.value) { setStatus(t("ct_ok"), "ok"); form.reset(); return; }          // bot: pretend, send nothing
    if ((Date.now() - startedAt) / 1000 < (c.minSeconds == null ? 3 : c.minSeconds)) { setStatus(t("ct_wait"), "bad"); return; }
    let last = 0; try { last = +localStorage.getItem("lw-contact-ts") || 0; } catch (e) {}
    if (Date.now() - last < (c.cooldownSeconds == null ? 60 : c.cooldownSeconds) * 1000) { setStatus(t("ct_cool"), "bad"); return; }
    if (!configured(c)) { setStatus(t("ct_unc"), "bad"); return; }
    btn.disabled = true; setStatus(t("ct_sending"), "");
    try {
      await send(c, data);
      try { localStorage.setItem("lw-contact-ts", String(Date.now())); } catch (e) {}
      form.reset(); $("cf-count").textContent = "0 / 1000"; setStatus(t("ct_ok"), "ok");
    } catch (err) { setStatus(t("ct_err"), "bad"); }
    finally { btn.disabled = false; }
  }

  document.addEventListener("submit", e => { if (e.target.id === "cf") { e.preventDefault(); submit(e.target); } });
  document.addEventListener("focusout", e => { if (e.target.closest && e.target.closest("#cf") && RULES[e.target.name]) validateOne(e.target.name); });
  document.addEventListener("input", e => {
    if (!(e.target.closest && e.target.closest("#cf"))) return;
    if (e.target.id === "cf-message") $("cf-count").textContent = e.target.value.length + " / 1000";
    if (e.target.getAttribute("aria-invalid") === "true" && RULES[e.target.name]) validateOne(e.target.name);
  });
})();
