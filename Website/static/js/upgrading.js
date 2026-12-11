// Upgrading page: show the versions after the one the reader uses, filtered by package, kind and text.
(function () {
  "use strict";
  var root = document.querySelector("[data-upgrade]");
  if (!root) return;
  var from = root.querySelector("[data-upgrade-from]");
  var pkg = root.querySelector("[data-upgrade-package]");
  var action = root.querySelector("[data-upgrade-action]");
  var search = root.querySelector("[data-upgrade-search]");
  var count = root.querySelector("[data-upgrade-count]");
  var earlier = root.querySelector("[data-upgrade-earlier]");
  var versions = Array.prototype.slice.call(root.querySelectorAll("[data-upgrade-version]"));
  var oldest = versions.length ? versions[0].getAttribute("data-upgrade-version") : "";

  function compare(a, b) {
    var x = a.split("."), y = b.split(".");
    for (var i = 0; i < Math.max(x.length, y.length); i++) {
      var d = (parseInt(x[i] || "0", 10)) - (parseInt(y[i] || "0", 10));
      if (d) return d;
    }
    return 0;
  }

  function apply() {
    var current = from.value, words = search.value.toLowerCase().split(/\s+/).filter(Boolean), shown = 0;
    earlier.hidden = compare(current, oldest) >= 0;
    versions.forEach(function (version) {
      var visible = compare(version.getAttribute("data-upgrade-version"), current) > 0, inVersion = 0;
      Array.prototype.forEach.call(version.querySelectorAll("[data-upgrade-area]"), function (area) {
        var inArea = 0;
        Array.prototype.forEach.call(area.querySelectorAll(".imo-upgrade-entry"), function (entry) {
          var packages = entry.getAttribute("data-packages").split(" ");
          var match = visible &&
            (!pkg.value || packages.indexOf("*") >= 0 || packages.indexOf(pkg.value) >= 0) &&
            (!action.value || entry.getAttribute("data-action") === action.value);
          if (match && words.length) {
            var text = (entry.getAttribute("data-text") || entry.textContent).toLowerCase();
            if (!entry.hasAttribute("data-text")) entry.setAttribute("data-text", text);
            match = words.every(function (word) { return text.indexOf(word) >= 0; });
          }
          entry.hidden = !match;
          if (match) inArea++;
        });
        // A group introduction stays while any entry of its group is shown.
        Array.prototype.forEach.call(area.querySelectorAll("[data-upgrade-group]"), function (intro) {
          var key = intro.getAttribute("data-upgrade-group");
          intro.hidden = !Array.prototype.some.call(area.querySelectorAll(".imo-upgrade-entry"), function (entry) {
            return !entry.hidden && entry.getAttribute("data-group") === key;
          });
        });
        area.hidden = !inArea;
        inVersion += inArea;
      });
      version.hidden = !inVersion;
      shown += inVersion;
    });
    count.textContent = shown === 1 ? "1 change" : shown + " changes";
    var params = new URLSearchParams();
    if (current) params.set("from", current);
    if (pkg.value) params.set("package", pkg.value);
    if (action.value) params.set("kind", action.value);
    history.replaceState(null, "", "?" + params.toString() + location.hash);
  }

  var query = new URLSearchParams(location.search);
  function select(control, value) {
    if (value && Array.prototype.some.call(control.options, function (o) { return o.value === value; })) control.value = value;
  }
  select(from, query.get("from"));
  var target = location.hash && document.getElementById(decodeURIComponent(location.hash.slice(1)));
  var targetVersion = target && target.closest("[data-upgrade-version]");
  if (targetVersion) {
    var wanted = targetVersion.getAttribute("data-upgrade-version");
    if (compare(wanted, from.value) <= 0) {
      Array.prototype.some.call(from.options, function (o) {
        if (compare(o.value, wanted) < 0) { from.value = o.value; return true; }
        return false;
      });
    }
  }
  select(pkg, query.get("package"));
  select(action, query.get("kind"));

  var timer;
  [from, pkg, action].forEach(function (control) { control.addEventListener("change", apply); });
  search.addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(apply, 150); });
  root.querySelector("[data-upgrade-filters]").addEventListener("submit", function (event) { event.preventDefault(); });
  apply();
  if (target) target.scrollIntoView();
})();
