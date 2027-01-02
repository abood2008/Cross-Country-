/* Shared app config & unified scroll coordinator (Cross Country) */
window.__APP_CONFIG = {
  name: "Cross Country",
  buildVersion: "v361",
  storagePrefix: "cross_country_",
  brandColor: "#2563EB"
};
window.__APP_BUILD_VER = "v361";

/* Point 2: Lightweight single-frame (rAF) scroll coordinator */
(function() {
  var listeners = [];
  var ticking = false;
  var boundTargets = new WeakSet();

  function flush() {
    ticking = false;
    for (var i = 0; i < listeners.length; i++) {
      try { listeners[i](); } catch (e) {}
    }
  }

  function onScroll() {
    if (ticking) return;
    ticking = true;
    requestAnimationFrame(flush);
  }

  window.__ccScrollBus = {
    add: function(fn, target) {
      if (typeof fn !== "function") return;
      listeners.push(fn);
      var el = target || window;
      if (el && !boundTargets.has(el)) {
        boundTargets.add(el);
        el.addEventListener("scroll", onScroll, { passive: true });
      }
    },
    trigger: onScroll
  };
})();
