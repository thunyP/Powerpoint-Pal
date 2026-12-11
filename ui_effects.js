// UI effects injected into the Streamlit page (runs inside a zero-height component iframe,
// so everything targets window.parent).
//  1. Inverted-color cursor: a circle that inverts whatever is beneath it.
//  2. Custom scrollbars (gold track, green thumb) that replace the browser's native ones.
//     Native scrollbars always show the system arrow, which broke the custom cursor while scrolling.
(function () {
  const d = window.parent.document, w = window.parent;

  // This script runs inside an iframe that Streamlit can reload. When that happens the old
  // copy's event listeners and timers die with the iframe, so the cursor would freeze while
  // the real mouse stays hidden. Tear down any previous install and set everything up again.
  if (w.__uiEffectsCleanup) { try { w.__uiEffectsCleanup(); } catch (e) { /* old iframe already gone */ } }
  d.querySelectorAll("#invert-cursor,#ui-effects-style,.cs-track").forEach(el => el.remove());
  d.documentElement.classList.remove("ic-on");
  const listeners = [], timers = [];
  let rafId = 0, alive = true;
  const on = (target, type, fn) => { target.addEventListener(type, fn); listeners.push([target, type, fn]); };
  w.__uiEffectsCleanup = () => {
    alive = false;
    listeners.forEach(([t, type, fn]) => t.removeEventListener(type, fn));
    timers.forEach(id => w.clearInterval(id));
    w.cancelAnimationFrame(rafId);
  };
  // Safety net: if this iframe is unloaded, put the normal mouse back right away.
  window.addEventListener("pagehide", () => {
    try { d.documentElement.classList.remove("ic-on"); const c = d.getElementById("invert-cursor"); if (c) c.remove(); } catch (e) {}
  });

  const GOLD = "#C9A227", GREEN = "#006400";
  const style = d.createElement("style");
  style.id = "ui-effects-style";
  style.textContent = `
    #invert-cursor{position:fixed;top:-100px;left:-100px;width:26px;height:26px;border-radius:50%;background:#fff;
      mix-blend-mode:difference;pointer-events:none;z-index:2147483647;transform:translate(-50%,-50%);
      transition:width .15s,height .15s;}
    #invert-cursor.hover{width:40px;height:40px;}
    /* the normal mouse is only hidden once the circle knows where the mouse is (after the first move) */
    html.ic-on,html.ic-on body,html.ic-on body *{cursor:none !important;}

    /* hide native scrollbars everywhere; scrolling still works with wheel, trackpad, keys and the custom bars */
    *{scrollbar-width:none !important;}
    *::-webkit-scrollbar{display:none !important;width:0 !important;height:0 !important;}

    .cs-track{position:fixed;z-index:999990;border-radius:6px;background:rgba(201,162,39,.18);
      border:1px solid rgba(201,162,39,.55);box-sizing:border-box;transition:width .15s,height .15s,opacity .2s;}
    .cs-thumb{position:absolute;border-radius:6px;background:${GREEN};border:1px solid ${GOLD};box-sizing:border-box;}
    .cs-track.v{width:8px;} .cs-track.h{height:8px;}
    .cs-track.v:hover,.cs-track.v.drag{width:12px;} .cs-track.h:hover,.cs-track.h.drag{height:12px;}
    .cs-track.drag .cs-thumb,.cs-thumb:hover{background:#0B7A0B;}`;
  d.head.appendChild(style);

  // ---------- 1. inverted cursor ----------
  const cursor = d.createElement("div");
  cursor.id = "invert-cursor";
  d.body.appendChild(cursor);
  const HOVER = "button,a,[role=tab],[data-baseweb=select],label,summary,.cs-track";
  on(d, "pointermove", e => {
    cursor.style.left = e.clientX + "px";
    cursor.style.top = e.clientY + "px";
    cursor.style.opacity = 1;
    d.documentElement.classList.add("ic-on");
    cursor.classList.toggle("hover", !!(e.target.closest && e.target.closest(HOVER)) || !!d.querySelector(".cs-track.drag"));
  });
  on(d.documentElement, "mouseleave", () => (cursor.style.opacity = 0));

  // ---------- 2. custom scrollbars ----------
  const SCROLLERS = 'main[data-testid="stMain"],[data-testid="stSidebarContent"],.dvn-scroller,textarea';
  const bars = new Map(); // element -> {v, h}

  function makeBar(el, axis) {
    const track = d.createElement("div"), thumb = d.createElement("div");
    track.className = "cs-track " + axis;
    thumb.className = "cs-thumb";
    track.appendChild(thumb);
    d.body.appendChild(track);
    const vert = axis === "v";
    const size = () => (vert ? [el.scrollHeight, el.clientHeight, track.clientHeight] : [el.scrollWidth, el.clientWidth, track.clientWidth]);

    // drag the thumb
    thumb.addEventListener("pointerdown", e => {
      e.preventDefault(); e.stopPropagation();
      thumb.setPointerCapture(e.pointerId);
      track.classList.add("drag");
      const start = vert ? e.clientY : e.clientX, startScroll = vert ? el.scrollTop : el.scrollLeft;
      const move = ev => {
        const [full, view, len] = size();
        const thumbLen = Math.max(24, (len * view) / full);
        const ratio = (full - view) / Math.max(1, len - thumbLen);
        const delta = ((vert ? ev.clientY : ev.clientX) - start) * ratio;
        if (vert) el.scrollTop = startScroll + delta; else el.scrollLeft = startScroll + delta;
      };
      const up = () => { track.classList.remove("drag"); thumb.removeEventListener("pointermove", move); thumb.removeEventListener("pointerup", up); };
      thumb.addEventListener("pointermove", move);
      thumb.addEventListener("pointerup", up);
    });
    // click the track to jump there
    track.addEventListener("pointerdown", e => {
      if (e.target !== track) return;
      const r = track.getBoundingClientRect();
      const [full, view] = size();
      const frac = vert ? (e.clientY - r.top) / r.height : (e.clientX - r.left) / r.width;
      const target = frac * full - view / 2;
      el.scrollTo({ [vert ? "top" : "left"]: target, behavior: "smooth" });
    });
    return { track, thumb, vert };
  }

  function scan() {
    d.querySelectorAll(SCROLLERS).forEach(el => {
      if (!bars.has(el)) bars.set(el, { v: makeBar(el, "v"), h: el.tagName === "TEXTAREA" ? null : makeBar(el, "h") });
    });
    for (const [el, b] of bars) if (!el.isConnected) { b.v.track.remove(); b.h && b.h.track.remove(); bars.delete(el); }
  }

  // visible part of an element = its rect clipped by the viewport and by the main scroll area it sits in
  const mainEl = () => d.querySelector('main[data-testid="stMain"]');
  function visibleRect(el) {
    let r = el.getBoundingClientRect();
    let top = Math.max(r.top, 0), bottom = Math.min(r.bottom, w.innerHeight), left = Math.max(r.left, 0), right = Math.min(r.right, w.innerWidth);
    const m = mainEl();
    if (m && m !== el && m.contains(el)) { const mr = m.getBoundingClientRect(); top = Math.max(top, mr.top); bottom = Math.min(bottom, mr.bottom); }
    return { r, top, bottom, left, right };
  }

  function place(el, bar) {
    if (!bar) return;
    const { track, thumb, vert } = bar;
    const full = vert ? el.scrollHeight : el.scrollWidth, view = vert ? el.clientHeight : el.clientWidth;
    const { r, top, bottom, left, right } = visibleRect(el);
    const hidden = full <= view + 1 || r.width < 20 || r.height < 20 || bottom - top < 10 || right - left < 10 || getComputedStyle(el).visibility === "hidden";
    track.style.display = hidden ? "none" : "block";
    if (hidden) return;
    const pad = 3;
    let tx, ty, len, T;
    if (vert) {
      T = track.offsetWidth; tx = r.right - T - pad; ty = r.top + pad; len = r.height - 2 * pad;
      Object.assign(track.style, { left: tx + "px", top: ty + "px", height: len + "px" });
    } else {
      T = track.offsetHeight; tx = r.left + pad; ty = r.bottom - T - pad; len = r.width - 2 * pad - 12;
      Object.assign(track.style, { left: tx + "px", top: ty + "px", width: len + "px" });
    }
    // clip whatever part of the track lies outside the visible area
    const extent = vert ? len : T;
    track.style.clipPath = `inset(${Math.max(0, top - ty)}px 0 ${Math.max(0, ty + extent - bottom)}px 0)`;
    const thumbLen = Math.max(24, (len * view) / full);
    const pos = ((vert ? el.scrollTop : el.scrollLeft) / (full - view)) * (len - thumbLen);
    Object.assign(thumb.style, vert
      ? { top: pos + "px", height: thumbLen + "px", left: "0", width: "100%" }
      : { left: pos + "px", width: thumbLen + "px", top: "0", height: "100%" });
  }

  function frame() {
    if (!alive) return;
    for (const [el, b] of bars) { place(el, b.v); place(el, b.h); }
    rafId = w.requestAnimationFrame(frame);
  }
  scan();
  timers.push(w.setInterval(scan, 700));
  rafId = w.requestAnimationFrame(frame);
})();
