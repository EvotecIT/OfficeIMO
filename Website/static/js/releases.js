// Releases pages: filters for the changelog (/changelog/) and the upgrade guide (/upgrading/).
(function () {
  "use strict";
  var each = function (list, fn) { Array.prototype.forEach.call(list, fn); };

  function words(input) { return input.value.toLowerCase().split(/\s+/).filter(Boolean); }
  function matchesText(element, terms) {
    if (!terms.length) return true;
    var text = element.getAttribute("data-text");
    if (text === null) { text = element.textContent.toLowerCase(); element.setAttribute("data-text", text); }
    return terms.every(function (term) { return text.indexOf(term) >= 0; });
  }
  function select(control, value) {
    if (value && Array.prototype.some.call(control.options, function (o) { return o.value === value; })) control.value = value;
  }
  function writeQuery(pairs) {
    var params = new URLSearchParams();
    pairs.forEach(function (pair) { if (pair[1]) params.set(pair[0], pair[1]); });
    var query = params.toString();
    history.replaceState(null, "", (query ? "?" + query : location.pathname) + location.hash);
  }
  function wire(form, controls, search, apply) {
    var timer;
    controls.forEach(function (control) { control.addEventListener("change", apply); });
    search.addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(apply, 150); });
    form.addEventListener("submit", function (event) { event.preventDefault(); });
  }
  function hashTarget() {
    return location.hash ? document.getElementById(decodeURIComponent(location.hash.slice(1))) : null;
  }

  // The sticky bar casts a shadow once content scrolls under it, and its height places the
  // sticky package headings and anchor targets below it.
  var bar = document.querySelector("[data-releases-bar]");
  if (bar) {
    var root = document.documentElement;
    var measure = function () { root.style.setProperty("--rel-bar-height", bar.offsetHeight + "px"); };
    var onScroll = function () {
      var stuck = getComputedStyle(bar).position === "sticky" && bar.getBoundingClientRect().top <= parseFloat(getComputedStyle(bar).top) + 1;
      if (stuck) bar.setAttribute("data-stuck", ""); else bar.removeAttribute("data-stuck");
    };
    measure();
    onScroll();
    if (window.ResizeObserver) new ResizeObserver(measure).observe(bar);
    window.addEventListener("scroll", onScroll, { passive: true });
  }

  // Changelog: releases newest first; "changes after X" shows the releases above X.
  var changelog = document.querySelector("[data-changelog]");
  if (changelog) {
    var since = changelog.querySelector("[data-changelog-since]");
    var pkg = changelog.querySelector("[data-changelog-package]");
    var kind = changelog.querySelector("[data-changelog-kind]");
    var search = changelog.querySelector("[data-changelog-search]");
    var count = changelog.querySelector("[data-changelog-count]");
    var empty = changelog.querySelector("[data-changelog-empty]");
    var releases = changelog.querySelectorAll("[data-changelog-release]");

    var applyChangelog = function () {
      var terms = words(search), filtering = !!(pkg.value || kind.value || terms.length), past = false, shown = 0, releasesShown = 0;
      each(releases, function (release) {
        if (since.value && release.id === since.value) past = true;
        var inRelease = 0, otherwise = 0;
        each(release.querySelectorAll("li[data-kind]"), function (item) {
          var packages = item.getAttribute("data-packages").split("|");
          var rest = !past &&
            (!pkg.value || packages.indexOf("*") >= 0 || packages.indexOf(pkg.value) >= 0) &&
            matchesText(item, terms);
          var match = rest &&
            (!kind.value || (kind.value === "breaking" ? item.getAttribute("data-breaking") === "true" : item.getAttribute("data-kind") === kind.value));
          item.hidden = !match;
          if (match) inRelease++;
          if (rest) otherwise++;
        });
        // Older breaking releases mark the release, not its changes: under Breaking they stay
        // with their upgrade link while the package and text filters still match the release.
        var breakingRelease = kind.value === "breaking" && release.hasAttribute("data-release-breaking") &&
          !past && (!(pkg.value || terms.length) || otherwise > 0);
        // Highlights repeat changes listed below; while filtering, only the matches show.
        each(release.querySelectorAll("[data-changelog-highlights]"), function (highlights) { highlights.hidden = filtering; });
        // Package groups open while filtering, so the matches are visible.
        each(release.querySelectorAll("[data-changelog-group]"), function (group) {
          var visible = group.querySelectorAll("li[data-kind]:not([hidden])").length;
          group.hidden = !visible;
          group.querySelector("[data-changelog-group-count]").textContent = visible;
          if (filtering) { group.open = visible > 0; group.setAttribute("data-opened", ""); }
          else if (group.hasAttribute("data-opened")) { group.open = false; group.removeAttribute("data-opened"); }
        });
        release.hidden = past || (filtering && !inRelease && !breakingRelease);
        if (!release.hidden) { shown += inRelease; releasesShown++; }
      });
      count.textContent = (shown === 1 ? "1 change" : shown.toLocaleString("en-US") + " changes") +
        (kind.value === "breaking" ? " in " + (releasesShown === 1 ? "1 release" : releasesShown + " releases") : "");
      empty.hidden = releasesShown > 0;
      writeQuery([["since", since.value], ["package", pkg.value], ["kind", kind.value]]);
    };

    var query = new URLSearchParams(location.search);
    select(since, query.get("since"));
    select(pkg, query.get("package"));
    select(kind, query.get("kind"));
    wire(changelog.querySelector("[data-changelog-filters]"), [since, pkg, kind], search, applyChangelog);
    applyChangelog();
    var target = hashTarget();
    if (target && target.hidden) { since.value = ""; applyChangelog(); }
    if (target) target.scrollIntoView({ behavior: "instant" });
  }

  // Upgrade guide: the versions after the one the reader uses, oldest first.
  var upgrade = document.querySelector("[data-upgrade]");
  if (upgrade) {
    var from = upgrade.querySelector("[data-upgrade-from]");
    var upPkg = upgrade.querySelector("[data-upgrade-package]");
    var action = upgrade.querySelector("[data-upgrade-action]");
    var upSearch = upgrade.querySelector("[data-upgrade-search]");
    var upCount = upgrade.querySelector("[data-upgrade-count]");
    var upEmpty = upgrade.querySelector("[data-upgrade-empty]");
    var earlier = upgrade.querySelector("[data-upgrade-earlier]");
    var versions = upgrade.querySelectorAll("[data-upgrade-version]");
    var oldest = versions.length ? versions[0].getAttribute("data-upgrade-version") : "";
    var compare = function (a, b) {
      var x = a.split("."), y = b.split(".");
      for (var i = 0; i < Math.max(x.length, y.length); i++) {
        var d = parseInt(x[i] || "0", 10) - parseInt(y[i] || "0", 10);
        if (d) return d;
      }
      return 0;
    };

    // Long explanations fold to a few lines; the API line, the table and the example stay visible.
    var collapseLong = function () {
      each(upgrade.querySelectorAll("[data-upgrade-body]:not([data-measured])"), function (body) {
        if (!body.offsetParent) return;
        body.setAttribute("data-measured", "");
        var lines = parseFloat(getComputedStyle(body).lineHeight) || 24;
        if (body.scrollHeight <= lines * 6.5) return;
        var more = body.nextElementSibling;
        body.setAttribute("data-collapsed", "");
        more.hidden = false;
        more.addEventListener("click", function () {
          var open = body.hasAttribute("data-collapsed");
          if (open) body.removeAttribute("data-collapsed"); else body.setAttribute("data-collapsed", "");
          more.setAttribute("aria-expanded", open ? "true" : "false");
          more.textContent = open ? "Show less" : "Show details";
        });
      });
    };

    var applyUpgrade = function () {
      var current = from.value, terms = words(upSearch), shown = 0;
      earlier.hidden = compare(current, oldest) >= 0;
      each(versions, function (version) {
        var visible = compare(version.getAttribute("data-upgrade-version"), current) > 0, inVersion = 0;
        each(version.querySelectorAll("[data-upgrade-area]"), function (area) {
          var inArea = 0;
          each(area.querySelectorAll(".imo-upgrade-entry"), function (entry) {
            var packages = entry.getAttribute("data-packages").split(" ");
            var match = visible &&
              (!upPkg.value || packages.indexOf("*") >= 0 || packages.indexOf(upPkg.value) >= 0) &&
              (!action.value || entry.getAttribute("data-action") === action.value) &&
              matchesText(entry, terms);
            entry.hidden = !match;
            if (match) inArea++;
          });
          // A group introduction stays while any entry of its group is shown.
          each(area.querySelectorAll("[data-upgrade-group]"), function (intro) {
            var key = intro.getAttribute("data-upgrade-group");
            intro.hidden = !Array.prototype.some.call(area.querySelectorAll(".imo-upgrade-entry"), function (entry) {
              return !entry.hidden && entry.getAttribute("data-group") === key;
            });
          });
          area.hidden = !inArea;
          area.querySelector("[data-upgrade-area-count]").textContent = inArea;
          inVersion += inArea;
        });
        version.hidden = !inVersion;
        shown += inVersion;
      });
      var target = "";
      each(versions, function (version) { if (!version.hidden) target = version.getAttribute("data-upgrade-version"); });
      // The tab counts every note after the version in use, whatever the other filters show.
      var tabCount = document.querySelector("[data-upgrade-tab-count]");
      if (tabCount) {
        var total = 0;
        each(versions, function (version) {
          if (compare(version.getAttribute("data-upgrade-version"), current) > 0) total += version.querySelectorAll(".imo-upgrade-entry").length;
        });
        tabCount.textContent = total.toLocaleString("en-US");
      }
      var label = from.value === "2.0" ? "2.x" : from.value;
      upCount.textContent = (shown === 1 ? "1 change" : shown.toLocaleString("en-US") + " changes") + (shown ? " from " + label + " to " + target : " to apply");
      collapseLong();
      upEmpty.hidden = shown > 0;
      writeQuery([["from", from.value], ["package", upPkg.value], ["kind", action.value]]);
    };

    var upQuery = new URLSearchParams(location.search);
    select(from, upQuery.get("from"));
    // A link to a note of a version the chosen one already includes starts from the version before it.
    var upTarget = hashTarget();
    var targetVersion = upTarget && upTarget.closest("[data-upgrade-version]");
    if (targetVersion && compare(targetVersion.getAttribute("data-upgrade-version"), from.value) <= 0) {
      var wanted = targetVersion.getAttribute("data-upgrade-version");
      Array.prototype.some.call(from.options, function (o) {
        if (compare(o.value, wanted) < 0) { from.value = o.value; return true; }
        return false;
      });
    }
    select(upPkg, upQuery.get("package"));
    select(action, upQuery.get("kind"));
    wire(upgrade.querySelector("[data-upgrade-filters]"), [from, upPkg, action], upSearch, applyUpgrade);
    each(upgrade.querySelectorAll("[data-upgrade-area]"), function (area) { area.addEventListener("toggle", collapseLong); });
    applyUpgrade();
    if (upTarget) {
      var area = upTarget.closest("[data-upgrade-area]");
      if (area) area.open = true;
      collapseLong();
      upTarget.scrollIntoView({ behavior: "instant" });
    }
  }
})();
