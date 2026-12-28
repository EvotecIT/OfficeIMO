// Benchmark pages (/benchmarks/): the view switcher. The choice lives in the address, so a view can be shared.
// Without this script the pages show every result.
(function () {
  "use strict";
  var page = document.querySelector("[data-bench-page]");
  var form = page && page.querySelector("[data-bench-filter]");
  if (!form) return;
  var overview = page.dataset.benchPage === "overview";
  var status = page.querySelector("[data-bench-status]");
  var empty = page.querySelector("[data-bench-empty]");
  var names = ["task", "against", "platform"];
  var rival = page.querySelector("[data-bench-rival]"), anyRival = rival.textContent;
  var results = overview ? JSON.parse(page.querySelector("[data-bench-results]").textContent) : [];
  var each = function (selector, action, root) { Array.prototype.forEach.call((root || page).querySelectorAll(selector), action); };

  function choice() {
    var chosen = {};
    names.forEach(function (name) { chosen[name] = form.elements[name].value; });
    return chosen;
  }

  function query(chosen) {
    var parameters = new URLSearchParams();
    names.forEach(function (name) { if (chosen[name]) parameters.set(name, chosen[name]); });
    var text = parameters.toString();
    return text ? "?" + text : "";
  }

  // An address may name something this page doesn't have; that part is ignored.
  function read() {
    var parameters = new URLSearchParams(location.search);
    names.forEach(function (name) {
      var select = form.elements[name], wanted = (parameters.get(name) || "").toLowerCase();
      var option = Array.prototype.find.call(select.options, function (item) { return item.value.toLowerCase() === wanted; });
      select.value = option ? option.value : select.options[0].value;
    });
    form.elements.format.value = form.dataset.area;
  }

  function show(share, tally) {
    ["faster", "even", "slower"].forEach(function (kind) {
      var bar = share.querySelector(".imo-bm-share__bar .is-" + kind);
      bar.style.flexGrow = tally[kind];
      bar.hidden = !tally[kind];
      share.querySelector("[data-count=" + kind + "]").textContent = tally[kind];
    });
  }

  function count(verdicts) {
    var tally = { faster: 0, even: 0, slower: 0, total: 0 };
    verdicts.forEach(function (verdict) {
      if (tally[verdict] === undefined) return;
      tally[verdict]++;
      tally.total++;
    });
    return tally;
  }

  // The page's own words describe all jobs; a view counts only the jobs it shows.
  function showJobs(label, jobs, set) {
    if (label.dataset.all === undefined) label.dataset.all = label.textContent;
    var format = label.dataset.benchJobs;
    label.textContent = set ? jobs + (format ? " " + format : "") + (jobs === 1 ? " job" : " jobs") : label.dataset.all;
  }

  function applyOverview(chosen, set) {
    var all = [], total = 0;
    each("[data-bench-format]", function (row) {
      var verdicts = [], jobs = {}, matches = 0;
      results.forEach(function (result) {
        if (result.area !== row.dataset.benchFormat || (chosen.task && result.task !== chosen.task) ||
          (chosen.platform && result.platform !== chosen.platform)) return;
        var verdict = chosen.against ? result.against[chosen.against] : result.verdict;
        if (!verdict) return;
        if (!jobs[result.job]) matches++;
        jobs[result.job] = true;
        verdicts.push(verdict);
      });
      row.hidden = !matches;
      total += matches;
      showJobs(row.querySelector("[data-bench-jobs]"), matches, set);
      // The sentence about the libraries describes all results, not a part of them.
      row.querySelector("[data-bench-rivals]").hidden = set;
      show(row.querySelector("[data-bench-share]"), count(verdicts));
      var link = row.querySelector("a");
      link.href = link.pathname + query(chosen);
      all = all.concat(verdicts);
    });
    showJobs(page.querySelector(".imo-bm-answer [data-bench-jobs]"), total, set);
    return all;
  }

  function applyArea(chosen) {
    var all = [];
    each("[data-bench-task]", function (section) {
      var cards = 0;
      each("[data-bench-card]", function (card) {
        var runs = 0;
        each(".imo-bm-run", function (run) {
          var answer = null;
          each(":scope > summary > [data-against]", function (item) {
            item.hidden = item.dataset.against !== chosen.against;
            if (!item.hidden) answer = item;
          }, run);
          var visible = (!chosen.platform || run.dataset.platform === chosen.platform) && !!answer;
          run.hidden = !visible;
          if (!visible) return;
          run.open = chosen.platform || runs === 0 ? true : run.hasAttribute("data-start-open");
          runs++;
          all.push(chosen.against ? answer.dataset.verdict : run.dataset.verdict);
          each(".imo-bm-chart li", function (row) {
            row.classList.toggle("is-dimmed", !!chosen.against && row.dataset.library !== chosen.against && !row.classList.contains("is-officeimo"));
          }, run);
        }, card);
        card.hidden = !runs;
        if (runs) cards++;
      }, section);
      section.hidden = !cards || (!!chosen.task && section.dataset.benchTask !== chosen.task);
    });
    if (chosen.task) {
      all = [];
      each("[data-bench-task]:not([hidden]) .imo-bm-run:not([hidden])", function (run) {
        var answer = run.querySelector(":scope > summary > [data-against]:not([hidden])");
        all.push(chosen.against ? answer.dataset.verdict : run.dataset.verdict);
      });
    }
    return all;
  }

  // The list of libraries follows the task and the system, and marks the chosen library.
  function applyRivals(chosen) {
    var verdicts = {};
    each("[data-bench-task]", function (section) {
      if (chosen.task && section.dataset.benchTask !== chosen.task) return;
      each(".imo-bm-run", function (run) {
        if (chosen.platform && run.dataset.platform !== chosen.platform) return;
        each(":scope > summary > [data-verdict]", function (answer) {
          (verdicts[answer.dataset.against] = verdicts[answer.dataset.against] || []).push(answer.dataset.verdict);
        }, run);
      }, section);
    });
    each("[data-bench-library]", function (row) {
      var name = row.dataset.benchLibrary, share = row.querySelector("[data-bench-share]"), on = name === chosen.against;
      row.hidden = !verdicts[name] && (!!share || !!chosen.task || !!chosen.platform);
      if (share && verdicts[name]) show(share, count(verdicts[name]));
      row.classList.toggle("is-chosen", on);
      var link = row.querySelector("a");
      link.setAttribute("aria-current", on ? "true" : "false");
      link.href = location.pathname + query({ task: chosen.task, against: name, platform: chosen.platform });
    });
  }

  function apply() {
    var chosen = choice(), set = false;
    names.forEach(function (name) {
      var select = form.elements[name], on = select.selectedIndex > 0;
      select.classList.toggle("is-set", on);
      set = set || on;
    });
    form.classList.toggle("is-set", set);
    var verdicts = overview ? applyOverview(chosen, set) : applyArea(chosen);
    if (!overview) {
      applyRivals(chosen);
      showJobs(page.querySelector(".imo-bm-answer [data-bench-jobs]"),
        page.querySelectorAll("[data-bench-task]:not([hidden]) [data-bench-card]:not([hidden])").length, set);
      each(".imo-bm-formats a", function (link) { link.href = link.pathname + query(chosen); });
    }
    var tally = count(verdicts);
    show(page.querySelector(".imo-bm-answer [data-bench-share]"), tally);
    status.textContent = tally.total + (tally.total === 1 ? " result" : " results") +
      (chosen.against ? " against " + chosen.against : "") + (set ? " in this view." : ".");
    page.querySelector("[data-bench-scope]").hidden = set;
    rival.textContent = chosen.against || anyRival;
    empty.hidden = verdicts.length > 0;
  }

  // A link to one comparison always shows it, whatever the view hides.
  function openTarget() {
    var target = location.hash ? document.getElementById(decodeURIComponent(location.hash.slice(1))) : null;
    if (!target || !page.contains(target)) return;
    if (target.closest("[hidden]")) reset();
    var closed = target.closest("details:not([open])");
    if (closed) closed.open = true;
    target.scrollIntoView();
  }

  function reset() {
    names.forEach(function (name) { form.elements[name].selectedIndex = 0; });
    history.replaceState(null, "", location.pathname + location.hash);
    apply();
  }

  form.addEventListener("change", function (event) {
    var chosen = choice();
    if (event.target.name === "format") {
      location.href = "/benchmarks/" + (event.target.value ? event.target.value + "/" : "") + query(chosen);
      return;
    }
    history.replaceState(null, "", location.pathname + query(chosen));
    apply();
  });
  // The library links work without this script too; here they keep the other choices, and a second click clears them.
  each("[data-bench-library] a", function (link) {
    link.addEventListener("click", function (event) {
      if (event.ctrlKey || event.metaKey || event.shiftKey || event.button) return;
      event.preventDefault();
      var name = link.parentNode.dataset.benchLibrary, select = form.elements.against;
      select.value = select.value === name ? "" : name;
      history.replaceState(null, "", location.pathname + query(choice()));
      apply();
    });
  });
  form.addEventListener("reset", function (event) { event.preventDefault(); reset(); });
  form.addEventListener("submit", function (event) { event.preventDefault(); });
  each("[data-bench-reset]", function (button) { button.addEventListener("click", reset); });
  window.addEventListener("popstate", function () { read(); apply(); });
  window.addEventListener("pageshow", function (event) { if (event.persisted) { read(); apply(); } });
  window.addEventListener("hashchange", openTarget);
  form.hidden = false;
  read();
  apply();
  openTarget();
})();
