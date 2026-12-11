// Changelog page: filter releases and changes by starting release, package, kind and text.
(function () {
  "use strict";
  var root = document.querySelector("[data-changelog]");
  if (!root) return;
  var since = root.querySelector("[data-changelog-since]");
  var pkg = root.querySelector("[data-changelog-package]");
  var kind = root.querySelector("[data-changelog-kind]");
  var search = root.querySelector("[data-changelog-search]");
  var count = root.querySelector("[data-changelog-count]");
  var releases = Array.prototype.slice.call(root.querySelectorAll("[data-changelog-release]"));

  function apply() {
    var words = search.value.toLowerCase().split(/\s+/).filter(Boolean), shown = 0, past = false;
    releases.forEach(function (release) {
      // Releases are newest first; "changes since X" shows the releases above X.
      if (since.value && release.id === since.value) past = true;
      var inRelease = 0;
      Array.prototype.forEach.call(release.querySelectorAll("li[data-kind]"), function (item) {
        var match = !past &&
          (!pkg.value || item.getAttribute("data-packages").split("|").indexOf(pkg.value) >= 0) &&
          (!kind.value || item.getAttribute("data-kind") === kind.value);
        if (match && words.length) {
          var text = item.textContent.toLowerCase();
          match = words.every(function (word) { return text.indexOf(word) >= 0; });
        }
        item.hidden = !match;
        if (match) inRelease++;
      });
      release.hidden = !inRelease && (past || pkg.value || kind.value || words.length);
      shown += inRelease;
    });
    count.textContent = shown === 1 ? "1 change" : shown + " changes";
    var params = new URLSearchParams();
    if (since.value) params.set("since", since.value);
    if (pkg.value) params.set("package", pkg.value);
    if (kind.value) params.set("kind", kind.value);
    var query = params.toString();
    history.replaceState(null, "", (query ? "?" + query : location.pathname) + location.hash);
  }

  var query = new URLSearchParams(location.search);
  [[since, "since"], [pkg, "package"], [kind, "kind"]].forEach(function (pair) {
    var value = query.get(pair[1]);
    if (value && Array.prototype.some.call(pair[0].options, function (o) { return o.value === value; })) pair[0].value = value;
  });
  var timer;
  [since, pkg, kind].forEach(function (control) { control.addEventListener("change", apply); });
  search.addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(apply, 150); });
  root.querySelector("[data-changelog-filters]").addEventListener("submit", function (event) { event.preventDefault(); });
  apply();
})();
