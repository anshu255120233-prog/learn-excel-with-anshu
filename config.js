/* config.js — the ONLY file you edit to connect the contact form.
   Everything here is PUBLIC by design (it ships to the browser). Never put a
   private key, API secret or password in this file. */
window.SITE_CONFIG = {
  provider: "formspree",            // "formspree" or "emailjs"
  formspree: {
    endpoint: "https://formspree.io/f/mvkaodbq"                    // e.g. "https://formspree.io/f/abcd1234"
  },
  emailjs: {
    serviceId: "",                  // e.g. "service_xxxxxxx"
    templateId: "",                 // e.g. "template_xxxxxxx"
    publicKey: ""                   // EmailJS PUBLIC key only (never the private key)
  },
  minSeconds: 3,                    // bots submit instantly; humans need a few seconds
  cooldownSeconds: 60               // one message per visitor per minute
};
