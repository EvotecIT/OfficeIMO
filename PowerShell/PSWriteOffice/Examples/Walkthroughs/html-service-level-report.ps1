$measures = @(
    [pscustomobject]@{ Name = 'Availability';             Actual = 99.94; Target = 99.9; Unit = '%';     HigherIsBetter = $true }
    [pscustomobject]@{ Name = 'First response';           Actual = 3.2;   Target = 4;    Unit = 'hours'; HigherIsBetter = $false }
    [pscustomobject]@{ Name = 'Resolution within target'; Actual = 88;    Target = 90;   Unit = '%';     HigherIsBetter = $true }
)

$rows = foreach ($measure in $measures) {
    $met = if ($measure.HigherIsBetter) { $measure.Actual -ge $measure.Target } else { $measure.Actual -le $measure.Target }
    $class, $result = if ($met) { 'met', 'Met' } else { 'miss', 'Below target' }
    "<tr><td>$($measure.Name)</td><td>$($measure.Actual) $($measure.Unit)</td><td>$($measure.Target) $($measure.Unit)</td><td class='$class'>$result</td></tr>"
}

@"
<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Monthly service review</title>
<style>
@page { size:A4; margin:18mm }
body { font:14px/1.5 Arial,sans-serif;color:#24324a }
header { background:#17365d;color:white;padding:24px } h1 { font-size:30px;margin:6px 0 }
h2 { font-size:20px;color:#17365d;margin-top:26px } .label { font-size:11px;letter-spacing:2px }
table { width:100%;border-collapse:collapse;margin:18px 0 } th { text-align:left;background:#e8eef8 }
th,td { padding:12px 8px;border-bottom:1px solid #cbd5e1 }
.met { color:#176b3a } .miss { color:#9a3412;font-weight:bold }
.note { background:#fff7ed;border-left:4px solid #c76a20;padding:15px }
footer { border-top:1px solid #cbd5e1;margin-top:28px;padding-top:12px;color:#526179;font-size:11px }
</style></head><body>
<header><p class="label">NORTHWIND / SERVICE OPERATIONS</p><h1>Monthly service review</h1><p>Request portal, August 2026</p></header>
<h2>Performance against agreed targets</h2>
<table><thead><tr><th>Measure</th><th>Actual</th><th>Target</th><th>Result</th></tr></thead><tbody>$($rows -join "`n")</tbody></table>
<div class="note"><strong>Attention required</strong><p>Resolution within target missed the agreed threshold. Review the oldest waiting requests and assign an owner to each next action.</p></div>
<h2>Follow-up actions</h2><ol><li>Separate customer waiting time from internal queue time.</li><li>Review the ten oldest requests with the service owner.</li><li>Recheck the measure after two weeks of targeted follow-up.</li></ol>
<h2>Measurement notes</h2><p>Availability uses the agreed service window. First response is the median elapsed time. Resolution reports the share completed within the agreed target.</p>
<footer>Prepared by Service Operations on 2 September 2026. Questions: service-review@northwind.example</footer>
</body></html>
"@ | Set-Content -Path .\service-review.html -Encoding utf8

Convert-OfficeDocument -Path .\service-review.html -OutputPath .\service-review.pdf
