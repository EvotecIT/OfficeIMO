// Roadmap page (/roadmap/): opens the area that a link points at.
(function () {
  "use strict";
  function openTarget() {
    var target = location.hash ? document.getElementById(decodeURIComponent(location.hash.slice(1))) : null;
    var area = target && target.closest("details.imo-roadmap-area");
    if (!area) return;
    area.open = true;
    target.scrollIntoView();
  }
  window.addEventListener("hashchange", openTarget);
  // The same link again changes no hash.
  document.addEventListener("click", function (event) {
    var link = event.target.closest && event.target.closest('a[href^="#"]');
    if (link && link.getAttribute("href") === location.hash) setTimeout(openTarget, 0);
  });
  openTarget();
})();
