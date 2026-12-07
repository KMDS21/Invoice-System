/* ==========================================================================
   Cyrus Invoice System — UI behaviour
   Theme switch, mobile sidebar, dropdowns, toasts, table filter. No deps.
   ========================================================================== */
(function () {
  "use strict";

  var root = document.documentElement;

  /* ------------------------------------------------------------------
     Theme (light / dark), persisted under "cyrus-theme"
     ------------------------------------------------------------------ */
  function currentTheme() {
    return root.classList.contains("dark") ? "dark" : "light";
  }

  function applyTheme(theme, persist) {
    var dark = theme === "dark";
    root.classList.toggle("dark", dark);
    if (persist) {
      try { localStorage.setItem("cyrus-theme", theme); } catch (e) {}
    }
    document.querySelectorAll("[data-theme-toggle]").forEach(function (btn) {
      btn.setAttribute("aria-pressed", dark ? "true" : "false");
      btn.setAttribute("aria-label", dark ? "Switch to light theme" : "Switch to dark theme");
      btn.setAttribute("title", dark ? "Light theme" : "Dark theme");
    });
    // let other scripts (snow) re-read theme-dependent values
    window.dispatchEvent(new Event("cyrus-theme-change"));
  }

  document.querySelectorAll("[data-theme-toggle]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      applyTheme(currentTheme() === "dark" ? "light" : "dark", true);
    });
  });
  applyTheme(currentTheme(), false);

  /* ------------------------------------------------------------------
     Mobile sidebar
     ------------------------------------------------------------------ */
  var sidebar = document.querySelector("[data-sidebar]");
  var scrim = document.querySelector("[data-scrim]");

  function closeSidebar() {
    if (sidebar) sidebar.classList.remove("open");
    if (scrim) scrim.classList.remove("show");
    document.body.style.overflow = "";
  }
  function openSidebar() {
    if (sidebar) sidebar.classList.add("open");
    if (scrim) scrim.classList.add("show");
    document.body.style.overflow = "hidden";
  }

  document.querySelectorAll("[data-toggle-sidebar]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      if (!sidebar) return;
      if (sidebar.classList.contains("open")) closeSidebar();
      else openSidebar();
    });
  });
  if (scrim) scrim.addEventListener("click", closeSidebar);
  if (sidebar) {
    sidebar.querySelectorAll("a").forEach(function (a) {
      a.addEventListener("click", closeSidebar);
    });
  }
  window.addEventListener("keydown", function (e) {
    if (e.key === "Escape") closeSidebar();
  });

  /* ------------------------------------------------------------------
     Dropdown menus
     ------------------------------------------------------------------ */
  function closeDropdowns(except) {
    document.querySelectorAll("[data-dropdown].open").forEach(function (d) {
      if (d !== except) {
        d.classList.remove("open");
        var t = d.querySelector("[data-dropdown-toggle]");
        if (t) t.setAttribute("aria-expanded", "false");
      }
    });
  }

  document.querySelectorAll("[data-dropdown-toggle]").forEach(function (btn) {
    btn.addEventListener("click", function (e) {
      e.stopPropagation();
      var host = btn.closest("[data-dropdown]");
      if (!host) return;
      var willOpen = !host.classList.contains("open");
      closeDropdowns(host);
      host.classList.toggle("open", willOpen);
      btn.setAttribute("aria-expanded", willOpen ? "true" : "false");
    });
  });
  document.addEventListener("click", function () { closeDropdowns(null); });
  document.addEventListener("keydown", function (e) {
    if (e.key === "Escape") closeDropdowns(null);
  });

  /* ------------------------------------------------------------------
     Toasts: auto-dismiss + close button
     ------------------------------------------------------------------ */
  function dismissToast(el) {
    if (!el || el.classList.contains("out")) return;
    el.classList.add("out");
    window.setTimeout(function () { el.remove(); }, 200);
  }

  document.querySelectorAll(".toast").forEach(function (toast) {
    window.setTimeout(function () { dismissToast(toast); }, 5200);
    var btn = toast.querySelector("[data-dismiss-toast]");
    if (btn) btn.addEventListener("click", function () { dismissToast(toast); });
  });

  /* ------------------------------------------------------------------
     Expandable detail rows:  <button data-expand="#rowId">
     ------------------------------------------------------------------ */
  document.querySelectorAll("[data-expand]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var row = document.querySelector(btn.getAttribute("data-expand"));
      if (!row) return;
      var open = row.hasAttribute("hidden");
      if (open) row.removeAttribute("hidden");
      else row.setAttribute("hidden", "");
      btn.setAttribute("aria-expanded", open ? "true" : "false");
    });
  });

  /* ------------------------------------------------------------------
     Client-side table filter:  <input data-filter="#tableId">
     ------------------------------------------------------------------ */
  document.querySelectorAll("[data-filter]").forEach(function (input) {
    var table = document.querySelector(input.getAttribute("data-filter"));
    if (!table) return;
    var emptyRow = table.parentElement.querySelector("[data-filter-empty]");
    input.addEventListener("input", function () {
      var q = input.value.trim().toLowerCase();
      var shown = 0;
      table.querySelectorAll("tbody tr").forEach(function (tr) {
        // detail rows follow their parent row, they are never matched directly
        if (tr.hasAttribute("data-detail")) return;
        if (tr.hasAttribute("data-filter-empty")) return;
        var hay = (tr.getAttribute("data-search") || tr.textContent || "").toLowerCase();
        var hit = !q || hay.indexOf(q) !== -1;
        tr.style.display = hit ? "" : "none";
        if (hit) shown++;
        // collapse any expanded products when the parent row is filtered out
        var btn = tr.querySelector("[data-expand]");
        if (btn) {
          var detail = document.querySelector(btn.getAttribute("data-expand"));
          if (detail && !hit) {
            detail.setAttribute("hidden", "");
            btn.setAttribute("aria-expanded", "false");
          }
        }
      });
      if (emptyRow) emptyRow.style.display = shown ? "none" : "";
    });
  });

  /* ------------------------------------------------------------------
     Confirmation for destructive actions
     ------------------------------------------------------------------ */
  document.querySelectorAll("[data-confirm]").forEach(function (el) {
    el.addEventListener("click", function (e) {
      if (!window.confirm(el.getAttribute("data-confirm"))) e.preventDefault();
    });
  });
})();
