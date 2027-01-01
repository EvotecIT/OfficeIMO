---
title: "How we measure"
description: "How the OfficeIMO benchmarks are measured: the same input, a checked result, one machine at a time, and a clear rule for when two libraries are about as fast."
meta.seo_title: "How the OfficeIMO benchmarks are measured"
layout: benchmarks
meta.raw_html: true
---

<div class="imo-bm"><div class="imo-bm-method">
<p class="imo-bm-lead">Every number on the <a href="/benchmarks/">benchmark pages</a> comes from a recorded run that you can open and repeat.</p>
<h2>The same work</h2>
<p>All libraries in a comparison get the same input and must do the same job. Their output is checked. A library that returns a wrong or incomplete result gets no time.</p>
<h2>One machine at a time</h2>
<p>All libraries in one result ran on the same computer, and the result names its processor. Different results can come from different computers, so never compare a time in one result with a time in another. Each library runs alone, first a few warm-ups, then at least ten timed runs. We show the median, the time in the middle.</p>
<p>The macOS results come from Macs with an Apple processor (ARM), the Windows results from a PC with an x64 processor. A result only holds for the system and processor it names. On the other one, a library can be faster or slower than the numbers here suggest, and the systems are not always measured on the same day.</p>
<h2>Faster, about even or slower</h2>
<p>No two runs take exactly the same time, so every time has a range that most likely holds the true value (a 95% confidence interval). When the ranges of two libraries overlap, we call them about even.</p>
<p>Many jobs are timed in several variants, such as short and long text. OfficeIMO counts as faster in a job when it beats the fastest other library in more than half of the variants, and as slower when it loses to it in more than half. Which library is the fastest can change from one variant to the next. Anything between is even or mixed. The chart shows the variant in the middle of OfficeIMO's results; all the others are one click away.</p>
<p>Where a page names one library, the same rule applies to that library alone. That is why OfficeIMO can be slower than the fastest library and still faster than the others.</p>
<h2>Different settings</h2>
<p>Some libraries have extra settings, such as more threads. Those times are shown next to the others and marked "not counted", because only like is counted against like.</p>
<h2>Memory</h2>
<p>Memory is what a library allocates in .NET during one run. It is left out where a library works in memory that .NET can't see.</p>
<h2>What we don't publish and why</h2>
<p>Some of our tests only compare OfficeIMO with itself, or don't yet compare the libraries fairly. The end of each format's page lists them. Libraries whose licence forbids publishing results are left out.</p>
<h2>Try it yourself</h2>
<p>Your files and your computer will give other numbers. <a href="/docs/capabilities/benchmarks/">Run the benchmarks</a> on your own machine before you decide.</p>
</div></div>
