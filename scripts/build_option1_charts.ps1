$root = Split-Path $PSScriptRoot -Parent
$m = Import-Csv "$root\analysis\option1_ri_monthly.csv" | % { [pscustomobject]@{Month=$_.Month;Persons=[int]$_.Persons;Cost=[double]$_.Cost;MoM=$(if($_.MoM){[int]$_.MoM}else{$null})} }
$s = Import-Csv "$root\analysis\option1_state_comparison.csv" | % { [pscustomobject]@{State=$_.State;Persons25=[int]$_.Persons25;Persons26=[int]$_.Persons26;PersonsPct=[double]$_.PersonsPct;BenPct=[double]$_.BenPct} }
$h = Get-Content "$root\scripts\option1_charts_template.html" -Raw -Encoding UTF8
$h = $h.Replace('/*MONTHLY*/', (ConvertTo-Json @($m) -Compress)).Replace('/*STATES*/', (ConvertTo-Json @($s) -Compress))
[IO.File]::WriteAllText("$root\analysis\option1_charts.html", $h, (New-Object Text.UTF8Encoding $false))
