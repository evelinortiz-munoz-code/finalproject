# Option 1 (state-funded SNAP backfill) analysis. Run: powershell -File scripts/option1_analysis.ps1
$root = Split-Path $PSScriptRoot -Parent
$out  = Join-Path $root 'analysis'; New-Item -ItemType Directory -Force $out | Out-Null
function Num($s){ if($s -match '[\d]'){ [double]($s -replace '[^\d\.\-]','') } else { $null } }
function Load($f){
  $rows = Import-Csv -Path (Join-Path $root "data\$f") -Header a,b,c,d,e,f | Select-Object -Skip 3
  $rows | ? { $_.a.Trim() -and $null -ne (Num $_.b) } | % { [pscustomobject]@{State=$_.a.Trim(); Jun25=Num $_.b; May26=Num $_.c; Jun26=Num $_.d} }
}
$PersD = Load "snap_personsjune2026.csv"; $BenD = Load "snap_benefitsjune2026.csv"
$st = foreach($pr in $PersD){ $br = $BenD | ? State -eq $pr.State; if($pr.State -eq "TOTAL"){continue}
  [pscustomobject]@{State=$pr.State; Persons25=$pr.Jun25; Persons26=$pr.Jun26
   PersonsPct=[math]::Round(100*($pr.Jun26/$pr.Jun25-1),1); Ben25=$br.Jun25; Ben26=$br.Jun26
   BenPct=[math]::Round(100*($br.Jun26/$br.Jun25-1),1)
   PerPerson25=[math]::Round($br.Jun25/$pr.Jun25,2); PerPerson26=[math]::Round($br.Jun26/$pr.Jun26,2)} }
$st = $st | ? { $_.State -notmatch '^(Guam|Virgin Islands|DOD|Commonwealth)' }   # 50 states + DC
$st | Export-Csv "$out\option1_state_comparison.csv" -NoTypeInformation
$sorted = $st | Sort PersonsPct
$ri = $st | ? State -eq 'Rhode Island'
$tot = ($PersD | ? State -eq "TOTAL"); $totB = ($BenD | ? State -eq "TOTAL")
"== A. RI vs other states (June 2025 -> June 2026), n=$($st.Count) =="
"RI persons {0}%  benefits {1}%   US persons {2}%  benefits {3}%" -f $ri.PersonsPct,$ri.BenPct,[math]::Round(100*($tot.Jun26/$tot.Jun25-1),1),[math]::Round(100*($totB.Jun26/$totB.Jun25-1),1)
$rank = ([array]$sorted.State).IndexOf('Rhode Island')+1
"RI rank by persons decline: $rank of $($st.Count) (1 = largest decline)"
$med = ($st.PersonsPct | Sort)[[int]($st.Count/2)]; "Median state persons change: $med%"
"Excess RI decline vs US: {0} pts = {1:N0} persons" -f ([math]::Round($ri.PersonsPct-100*($tot.Jun26/$tot.Jun25-1),1)), ($ri.Persons25*($ri.PersonsPct/100-($tot.Jun26/$tot.Jun25-1)))
"New England:"; $st | ? State -match '^(Connecticut|Maine|Massachusetts|New Hampshire|Rhode Island|Vermont)$' | Sort PersonsPct | ft State,PersonsPct,BenPct,PerPerson26 -auto | Out-String
"Ten largest declines:"; $sorted | select -First 10 | ft State,PersonsPct,BenPct -auto | Out-String

"== B. RI monthly series (from FY25/FY26 workbooks) =="
$xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false
$m=@()
foreach($f in 'FY25','FY26'){ $wb=$xl.Workbooks.Open("$root\data\$f.xlsx",0,$true); $ws=$wb.Worksheets.Item('NERO')
  $s=0; for($r=5;$r -le $ws.UsedRange.Rows.Count;$r++){ if($ws.Cells($r,1).Text -eq 'Rhode Island'){$s=$r} }
  for($r=$s+1;$r -le $s+12;$r++){ $d=$ws.Cells($r,1).Text; $p=Num $ws.Cells($r,3).Text; if($p){ $m+=[pscustomobject]@{Month=$d;Persons=$p;Cost=Num $ws.Cells($r,4).Text;PerPerson=Num $ws.Cells($r,6).Text} } }
  $wb.Close($false) }
$xl.Quit()
$prev=$null; foreach($x in $m){ $x | Add-Member MoM $(if($prev){ $x.Persons-$prev.Persons } else { $null }); $prev=$x }
$m | Export-Csv "$out\option1_ri_monthly.csv" -NoTypeInformation
$m | ft Month,Persons,Cost,PerPerson,MoM -auto | Out-String
$pk=$m | sort Persons -desc | select -First 1; $last=$m[-1]
"Peak {0} {1:N0} -> {2} {3:N0}: {4:N0} persons ({5:P1})" -f $pk.Month,$pk.Persons,$last.Month,$last.Persons,($last.Persons-$pk.Persons),($last.Persons/$pk.Persons-1)
$mo=$m|? MoM|sort MoM|select -First 3; "Three largest monthly drops: " + (($mo|%{"$($_.Month) $($_.MoM)"}) -join '; ')
$avgAfter = (($m | ? { $_.Month -match '2025|2026' -and $_.Month -ne 'Jun 2026' -and $_.MoM -and $_.Month -notmatch 'Jan 2025|Feb 2025|Mar 2025|Apr 2025|May 2025|Jun 2025|Dec 2024|Nov 2024' }) | measure MoM -Average).Average
"Avg monthly change Jul25-May26 (ex-Jun26): {0:N0}; Jun26: {1:N0}" -f $avgAfter, $last.MoM

"== C. Backfill cost scenarios =="
$lossP = $ri.Persons25-$ri.Persons26; $lossD = $ri.Ben25-$ri.Ben26
"Total monthly benefit loss: `${0:N0}  (annualized `${1:N1}M). Persons lost: {2:N0}" -f $lossD,($lossD*12/1e6),$lossP
$caseload = $lossP*$ri.PerPerson25; $level = ($ri.PerPerson25-$ri.PerPerson26)*$ri.Persons26
"Decomposition: caseload effect `${0:N0} ({1:P0}); benefit-per-person effect `${2:N0} ({3:P0})" -f $caseload,($caseload/$lossD),$level,($level/$lossD)
$excessP = $ri.Persons25*($ri.PersonsPct/100-($tot.Jun26/$tot.Jun25-1)); $excessD=-$excessP*$ri.PerPerson25
"RI-specific excess (vs US decline): {0:N0} persons ~ `${1:N2}M/mo (`${2:N1}M/yr)" -f -$excessP,($excessD/1e6),($excessD*12/1e6)
$rows=foreach($cov in 1.0,0.75,0.5,0.25){ foreach($rep in 1.0,0.75,0.5){
  $mo=$caseload*$cov*$rep; [pscustomobject]@{PctOfLostPersonsCovered=[int](100*$cov);BenefitReplacementPct=[int](100*$rep);MonthlyCost=[math]::Round($mo);AnnualCost=[math]::Round($mo*12);PctOfLossRecovered=[math]::Round(100*$mo/$lossD,1);AnnualCostPerPersonCovered=[math]::Round($mo*12/($lossP*$cov),0)} } }
$rows | Export-Csv "$out\option1_backfill_scenarios.csv" -NoTypeInformation
$rows | ft -auto | Out-String
"Forward scenarios (full caseload backfill vs June 2025 baseline, next 12 months):"
$flat=$caseload*12; $trend=0; $j=[array]::IndexOf(($m.Month),"Jun 2025"); $slope=($m[-1].Persons-$m[$j].Persons)/($m.Count-1-$j)
$k=1..12 | % { ($lossP + (-$slope)*$_ ) * $ri.PerPerson25 }; $trend=($k|measure -Sum).Sum
"  Flat at Jun26 level: `${0:N1}M   Trend continues (~{1:N0} persons/mo): `${2:N1}M" -f ($flat/1e6),$slope,($trend/1e6)
"Share of RI's June-2025 monthly SNAP dollars lost: {0:P1}" -f ($lossD/$ri.Ben25)
