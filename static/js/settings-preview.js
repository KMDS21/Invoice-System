/* Settings → live invoice PDF preview.
   Regenerates the real PDF from the current (unsaved) form values. */
(function () {
  "use strict";

  var form = document.querySelector("[data-preview-form]");
  var frame = document.getElementById("settings-pdf-preview");
  var status = document.querySelector("[data-preview-status]");
  var openLink = document.querySelector("[data-preview-open]");
  var pulse = document.querySelector("[data-preview-pulse]");
  var previewTitle = document.querySelector("[data-preview-title]");
  var docInput = document.querySelector("[data-preview-doc-input]");
  var docButtons = Array.prototype.slice.call(document.querySelectorAll("[data-preview-doc]"));
  if (!form || !frame) return;

  var DEBOUNCE_MS = 400;
  var timer = null;
  var controller = null;
  var currentUrl = null;
  var requestId = 0;
  var firstLoad = true;

  function setBusy(busy) {
    if (status) {
      status.hidden = !busy;
      if (busy && firstLoad) status.textContent = "Building preview…";
      else if (busy) status.textContent = "Updating preview…";
    }
    if (pulse) pulse.classList.toggle("is-busy", busy);
  }

  function render() {
    var id = ++requestId;
    if (controller) controller.abort();
    controller = new AbortController();
    setBusy(true);

    fetch("/settings/preview.pdf", {
      method: "POST",
      body: new FormData(form),
      credentials: "same-origin",
      signal: controller.signal,
      cache: "no-store"
    })
      .then(function (res) {
        if (!res.ok) throw new Error("Preview request failed: " + res.status);
        return res.blob();
      })
      .then(function (blob) {
        if (id !== requestId) return;
        var url = URL.createObjectURL(blob);
        frame.src = url + "#toolbar=0&navpanes=0&view=Fit";
        if (openLink) openLink.href = url;
        if (currentUrl) URL.revokeObjectURL(currentUrl);
        currentUrl = url;
        firstLoad = false;
      })
      .catch(function (err) {
        if (err && err.name === "AbortError") return;
        console.warn("Invoice preview:", err);
        if (status) {
          status.hidden = false;
          status.textContent = "Preview unavailable — save and try again";
        }
      })
      .finally(function () {
        if (id === requestId) setBusy(false);
      });
  }

  function schedule() {
    clearTimeout(timer);
    timer = setTimeout(render, DEBOUNCE_MS);
  }

  form.addEventListener("input", schedule);
  form.addEventListener("change", schedule);

  docButtons.forEach(function (btn) {
    btn.addEventListener("click", function () {
      var doc = btn.getAttribute("data-preview-doc") || "invoice";
      if (docInput) docInput.value = doc;
      docButtons.forEach(function (other) {
        var active = other === btn;
        other.classList.toggle("is-active", active);
        other.setAttribute("aria-pressed", active ? "true" : "false");
      });
      if (previewTitle) previewTitle.textContent = (doc === "quotation" ? "Quotation" : "Invoice") + " preview";
      render();
    });
  });

  // Initial render from the saved values already on the form.
  render();
})();
