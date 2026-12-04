/* Consent handling: terms banner + first-download confirmation.
   No cookies, no tracking — only localStorage for preferences and consent records. */
(function () {
  "use strict";

  var VERSION = "2026-12-04";
  var SITE_KEY = "oot:consent";
  var DOWNLOAD_KEY = "oot:download-consent";

  function read(key) {
    try {
      var raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : null;
    } catch (err) {
      return null;
    }
  }

  function write(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
    } catch (err) {
      /* storage blocked: consent stays for this session only */
    }
  }

  function isAccepted(key) {
    var record = read(key);
    return Boolean(record && record.version === VERSION && record.accepted === true);
  }

  function record(key, accepted) {
    write(key, {
      version: VERSION,
      accepted: accepted,
      date: new Date().toISOString(),
    });
  }

  var banner = document.getElementById("consentBanner");
  var acceptBtn = document.getElementById("consentAccept");
  var dialog = document.getElementById("consentModal");
  var check = document.getElementById("consentCheck");
  var continueBtn = document.getElementById("consentContinue");
  var cancelBtn = document.getElementById("consentCancel");
  var pendingHref = "";

  function setBanner(visible) {
    if (!banner) return;
    banner.hidden = !visible;
    document.body.classList.toggle("has-consent-banner", visible);
  }

  function openBanner() {
    setBanner(true);
    if (acceptBtn) acceptBtn.focus();
  }

  if (banner && acceptBtn) {
    if (!isAccepted(SITE_KEY)) setBanner(true);

    acceptBtn.addEventListener("click", function () {
      record(SITE_KEY, true);
      setBanner(false);
    });

    Array.prototype.forEach.call(document.querySelectorAll("[data-consent-open]"), function (btn) {
      btn.addEventListener("click", function (event) {
        event.preventDefault();
        record(SITE_KEY, false);
        openBanner();
      });
    });
  }

  function closeDialog() {
    if (dialog && dialog.open) dialog.close();
    pendingHref = "";
    if (check) check.checked = false;
    if (continueBtn) continueBtn.disabled = true;
  }

  function openDownloadDialog(href) {
    if (!dialog) return;
    pendingHref = href;
    if (check) check.checked = false;
    if (continueBtn) continueBtn.disabled = true;
    if (typeof dialog.showModal === "function") dialog.showModal();
    else dialog.setAttribute("open", "");
  }

  function startDownload(href) {
    var link = document.createElement("a");
    link.href = href;
    link.download = "";
    link.rel = "noopener noreferrer";
    link.style.display = "none";
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }

  if (dialog && check && continueBtn) {
    check.addEventListener("change", function () {
      continueBtn.disabled = !check.checked;
    });

    if (cancelBtn) cancelBtn.addEventListener("click", closeDialog);

    dialog.addEventListener("cancel", function () {
      pendingHref = "";
      check.checked = false;
      continueBtn.disabled = true;
    });

    continueBtn.addEventListener("click", function () {
      if (!check.checked || !pendingHref) return;
      record(DOWNLOAD_KEY, true);
      var href = pendingHref;
      closeDialog();
      startDownload(href);
    });

    // Gate the first real download behind an explicit confirmation.
    document.addEventListener(
      "click",
      function (event) {
        var link = event.target && event.target.closest ? event.target.closest("a[download]") : null;
        if (!link) return;
        if (!link.closest("#modalContent")) return;
        if (!link.href) return;
        if (isAccepted(DOWNLOAD_KEY)) return;

        event.preventDefault();
        openDownloadDialog(link.href);
      },
      false,
    );
  }

  // Footer link can also reopen the notice; expose a tiny hook for tests/debugging.
  window.OOT_CONSENT = {
    version: VERSION,
    hasSiteConsent: function () {
      return isAccepted(SITE_KEY);
    },
    hasDownloadConsent: function () {
      return isAccepted(DOWNLOAD_KEY);
    },
    open: openBanner,
  };
})();
