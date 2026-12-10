$root = Split-Path $PSScriptRoot -Parent
$m = Import-Csv "$root\analysis\option1_ri_monthly.csv" | % { [pscustomobject]@{Month=$_.Month;Persons=[int]$_.Persons;Cost=[double]$_.Cost;MoM=$(if($_.MoM){[int]$_.MoM}else{$null})} }
$s = Import-Csv "$root\analysis\option1_state_comparison.csv" | % { [pscustomobject]@{State=$_.State;Persons25=[int]$_.Persons25;Persons26=[int]$_.Persons26;PersonsPct=[double]$_.PersonsPct;BenPct=[double]$_.BenPct} }
$t = Get-Content "$root\scripts\option1_charts_template.html" -Raw -Encoding UTF8
# reuse chart code: everything after the data line inside the chart <script>
$js = [regex]::Match($t,'(?s)const NS=.*?(?=</script>)').Value
$js = $js.Replace('var(--surface)','#fff').Replace('--surface','--surface')
$h = Get-Content "$root\scripts\option1_report_template.html" -Raw -Encoding UTF8
$h = $h.Replace('/*MONTHLY*/',(ConvertTo-Json @($m) -Compress)).Replace('/*STATES*/',(ConvertTo-Json @($s) -Compress)).Replace('/*CHARTJS*/',$js)
$html = "$root\analysis\option1_report.html"
[IO.File]::WriteAllText($html,$h,(New-Object Text.UTF8Encoding $false))
$edge='C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
& $edge --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="$root\analysis\Option1_Analysis_Summary.pdf" "file:///$($html.Replace('\','/'))" | Out-Null
