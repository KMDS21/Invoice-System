/* ==========================================================================
   December snow — canvas field + year-round topbar toggle
   Adapted for the Cyrus Invoice app:
     • one fixed canvas in front of the page (opaque cards hide anything behind)
     • pointer-events: none, so the UI stays fully usable
     • auto-on for the whole of December, off otherwise
     • the topbar icon remembers an explicit choice at any time of year
     • ?snow=on / ?snow=off forces a state for testing (not persisted)
     • respects prefers-reduced-motion and pauses when the tab is hidden
   ========================================================================== */
(function () {
  "use strict";

  var KEY = "cyrus-snow";
  var GLYPHS = ["\u2744", "\u2746"]; // ❄ ❆
  var FONT = '"Segoe UI Symbol", "Apple Symbols", "Noto Sans Symbols 2", "DejaVu Sans", sans-serif';

  var canvas = document.getElementById("snow");
  if (!canvas) return;

  var root = document.documentElement;
  var toggle = document.getElementById("snow-toggle");

  /* ---------------------------------------------------------------- state */
  function inSeason() {
    return new Date().getMonth() === 11; // December, local time
  }

  function storedPref() {
    try { return localStorage.getItem(KEY); } catch (e) { return null; }
  }

  function urlOverride() {
    try {
      var v = new URLSearchParams(window.location.search).get("snow");
      return v === "on" || v === "off" ? v : null;
    } catch (e) {
      return null;
    }
  }

  function motionReduced() {
    if (root.getAttribute("data-motion") === "off") return true;
    return typeof window.matchMedia === "function" &&
      window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  }

  /** Explicit "on"/"off" wins; otherwise snow comes with December. */
  function shouldRun() {
    var forced = urlOverride();
    if (forced) return forced === "on";
    if (motionReduced()) return false;
    var pref = storedPref();
    if (pref === "on") return true;
    if (pref === "off") return false;
    return inSeason();
  }

  /* ------------------------------------------------------------- elements */
  var ctx = null;
  try { ctx = canvas.getContext("2d"); } catch (e) { ctx = null; }

  var w = 0, h = 0, ink = "#9aa4ef";
  var flakes = [];
  var raf = 0;
  var sprites = new Map();

  var rnd = mulberry32(20261201);
  function mulberry32(seed) {
    return function () {
      seed = (seed + 0x6d2b79f5) | 0;
      var t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }
  function clamp(n, lo, hi) { return Math.min(hi, Math.max(lo, n)); }

  function readInk() {
    if (!ctx) return;
    var v = getComputedStyle(canvas).getPropertyValue("--snow-ink").trim();
    if (v) ink = v;
  }

  function build(w, h) {
    var k = clamp(Math.sqrt((w * h) / (1440 * 900)), 0.45, 1);
    var out = [];
    function add(n, size, speed, alpha, kind) {
      var count = Math.round(n * k);
      for (var i = 0; i < count; i++) {
        out.push({
          x: rnd() * w,
          y: rnd() * h,
          size: size[0] + rnd() * (size[1] - size[0]),
          speed: speed[0] + rnd() * (speed[1] - speed[0]),
          drift: rnd() * Math.PI * 2,
          alpha: alpha[0] + rnd() * (alpha[1] - alpha[0]),
          kind: kind,
          angle: rnd() * Math.PI * 2,
          spin: (rnd() - 0.5) * 0.03,
          shape: kind === "glyph" ? GLYPHS[Math.floor(rnd() * GLYPHS.length)] : ""
        });
      }
    }
    add(20, [1, 2], [0.45, 1], [0.4, 0.62], "dot");
    add(20, [2.5, 4], [0.35, 0.9], [0.32, 0.5], "dot");
    add(14, [10, 24], [0.25, 0.6], [0.3, 0.55], "glyph");
    return out;
  }

  function glyphSprite(shape, size) {
    var px = Math.max(10, Math.round(size));
    var key = shape + ":" + px;
    var hit = sprites.get(key);
    if (hit) return hit;

    var pad = 2;
    var box = px + pad * 2;
    var sprite = document.createElement("canvas");
    sprite.width = sprite.height = box;
    var g = sprite.getContext("2d");
    if (g) {
      g.textAlign = "center";
      g.textBaseline = "middle";
      g.font = px + "px " + FONT;
      g.fillStyle = ink;
      g.fillText(shape, box / 2, box / 2);
    }
    sprites.set(key, sprite);
    return sprite;
  }

  function resize() {
    var dpr = Math.min(window.devicePixelRatio || 1, 2);
    w = window.innerWidth;
    h = window.innerHeight;
    canvas.width = Math.round(w * dpr);
    canvas.height = Math.round(h * dpr);
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    flakes = build(w, h);
  }

  function draw() {
    ctx.clearRect(0, 0, w, h);

    for (var i = 0; i < flakes.length; i++) {
      var f = flakes[i];
      f.y += f.speed;
      f.drift += 0.01;
      f.x += Math.sin(f.drift) * 0.6;

      if (f.y > h + 16) { f.y = -16; f.x = rnd() * w; }
      if (f.x < -16) f.x = w + 16;
      else if (f.x > w + 16) f.x = -16;

      if (f.kind === "glyph") {
        var sprite = glyphSprite(f.shape, f.size);
        ctx.save();
        ctx.globalAlpha = f.alpha;
        ctx.translate(f.x, f.y);
        ctx.rotate(f.angle);
        ctx.drawImage(sprite, -sprite.width / 2, -sprite.height / 2);
        ctx.restore();
        f.angle += f.spin;
      } else {
        ctx.globalAlpha = f.alpha;
        ctx.fillStyle = ink;
        ctx.beginPath();
        ctx.arc(f.x, f.y, f.size, 0, Math.PI * 2);
        ctx.fill();
      }
    }
    ctx.globalAlpha = 1;
  }

  function frame() {
    draw();
    raf = window.requestAnimationFrame(frame);
  }
  function play() {
    if (!raf && !document.hidden) raf = window.requestAnimationFrame(frame);
  }
  function pause() {
    if (raf) { window.cancelAnimationFrame(raf); raf = 0; }
  }

  /* ------------------------------------------------------------ observers */
  function onThemeChange() {
    readInk();
    sprites.clear();
  }

  /* --------------------------------------------------------------- toggle */
  function paintToggle(on, season) {
    if (!toggle) return;
    toggle.setAttribute("aria-pressed", on ? "true" : "false");
    toggle.setAttribute("aria-label", on ? "Turn off the snow effect" : "Turn on the snow effect");
    toggle.title = on ? "Snow: on (click to turn off)" : "Snow: off (click to turn on)";
    toggle.classList.toggle("is-season", !!season);
  }

  function apply() {
    var on = shouldRun();
    root.setAttribute("data-snow", on ? "on" : "off");
    paintToggle(on, inSeason());

    if (!ctx) return; // no canvas support: page untouched

    if (!on) {
      pause();
      if (w && h) ctx.clearRect(0, 0, w, h);
      return;
    }
    readInk();
    sprites.clear();
    resize();
    play();
  }

  if (toggle) {
    toggle.addEventListener("click", function () {
      var on = shouldRun();
      try { localStorage.setItem(KEY, on ? "off" : "on"); } catch (e) {}
      toggle.classList.remove("turning");
      void toggle.offsetWidth; // restart the little spin
      toggle.classList.add("turning");
      apply();
    });
  }

  /* ---------------------------------------------------------------- events */
  var resizeTimer = 0;
  window.addEventListener("resize", function () {
    window.clearTimeout(resizeTimer);
    resizeTimer = window.setTimeout(function () {
      if (root.getAttribute("data-snow") === "on") resize();
    }, 150);
  });

  document.addEventListener("visibilitychange", function () {
    if (root.getAttribute("data-snow") !== "on") { pause(); return; }
    if (document.hidden) pause(); else play();
  });

  window.addEventListener("storage", function (e) {
    if (e.key === KEY) apply();
  });

  window.addEventListener("cyrus-theme-change", onThemeChange);

  // a page left open across midnight on 30 November picks December up itself
  window.setInterval(function () { if (!urlOverride()) apply(); }, 60 * 60 * 1000);

  apply();
})();
