# Option 2 (enrollment, retention, access) analysis.
# Inputs (committed in analysis/): option1_state_comparison.csv, map/ri_county_food_insecurity_2024.csv. No Excel or network needed.
# Run: powershell -File scripts/option2_scripts/option2_analysis.ps1
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent; $out = Join-Path $root 'analysis\option2'; New-Item -ItemType Directory -Force $out | Out-Null
$st = Import-Csv "$root\analysis\option1_state_comparison.csv"; $ri = $st | ? State -eq 'Rhode Island'
$P25=[double]$ri.Persons25; $P26=[double]$ri.Persons26; $b=[double]$ri.PerPerson25; $L=$P25-$P26
$med = ($st | % {[double]$_.PersonsPct} | Sort)[[int]($st.Count/2)]
$riPct = 100*($P26/$P25-1)
"== Inputs =="
"RI participants {0:N0} -> {1:N0}; lost {2:N0}; June 2025 avg benefit `${3:N2}/person/mo (`${4:N0}/yr)" -f $P25,$P26,$L,$b,($b*12)
"Median state change {0}%; RI {1:N1}%" -f $med,$riPct

"`n== A. How big is the addressable pool? (rough proxies, NOT measured) =="
$exUS = $P25*(-$riPct/100 - 0.12778)   # RI decline beyond the US total (-12.78% = 36,352,716 / 41,678,341 - 1)
$exMed= $P25*(-$riPct/100 + $med/100)   # RI decline beyond the median state
$pool=@(
 [pscustomobject]@{Proxy='RI decline beyond neighbors CT/MA (~0: they fell by a similar amount)';People=0},
 [pscustomobject]@{Proxy='RI decline beyond the US total (-12.8%)';People=[math]::Round($exUS)},
 [pscustomobject]@{Proxy='RI decline beyond the median state';People=[math]::Round($exMed)},
 [pscustomobject]@{Proxy='All lost participants (ceiling)';People=[math]::Round($L)})
$pool | ft -auto | Out-String; $pool | Export-Csv "$out\option2_addressable_pool.csv" -NoTypeInformation

"== B. Re-enrollment scenarios: people recovered, benefits restored, break-even program spend =="
$fullCost = $b*12                       # state cost per person-year of a full backfill
$rows = foreach($el in 0.10,0.25,0.50,0.75){ foreach($rr in 0.25,0.50,0.75){
  $n=$L*$el*$rr
  [pscustomobject]@{StillEligiblePct=[int](100*$el);ReEnrolledOfEligiblePct=[int](100*$rr);PeopleRecovered=[math]::Round($n)
   FederalBenefitsRestoredPerYear=[math]::Round($n*$fullCost);PctOfMonthlyLossRecovered=[math]::Round(100*$n*$b/($L*$b+($P26*(($b)-[double]$ri.PerPerson26))),1)
   BreakEvenBudget_NoStateShare=[math]::Round($n*$fullCost);BreakEvenBudget_15pctStateShare=[math]::Round($n*$fullCost*0.85)} } }
$rows | Export-Csv "$out\option2_reenrollment_scenarios.csv" -NoTypeInformation
$rows | select StillEligiblePct,ReEnrolledOfEligiblePct,PeopleRecovered,FederalBenefitsRestoredPerYear,PctOfMonthlyLossRecovered,BreakEvenBudget_15pctStateShare | ft -auto | Out-String
"Break-even = most the state could spend per year on Option 2 for those people and still match the cost of backfilling them at full benefit (`${0:N0} per person-year; `${1:N0} if the state also owes a 15% benefit share)." -f $fullCost,($fullCost*0.85)

"== C. County view: who is income-eligible? (Feeding America 2024) =="
$c = Import-Csv "$root\analysis\map\ri_county_food_insecurity_2024.csv" | % {
  $fi=[double]$_.FoodInsecurePersons; $el=$fi*[double]$_.PctFI_AtOrBelowSnapThreshold/100
  [pscustomobject]@{County=$_.County;FoodInsecurePersons=$fi;PctAtOrBelowSnapLimit=[double]$_.PctFI_AtOrBelowSnapThreshold;IncomeEligibleFoodInsecure=[math]::Round($el);AboveSnapLimit=[math]::Round($fi-$el);ChildRate=[double]$_.ChildFoodInsecurityRate} }
$totFI=($c|measure FoodInsecurePersons -Sum).Sum; $totEl=($c|measure IncomeEligibleFoodInsecure -Sum).Sum
$c | % { $_ | Add-Member ShareOfStateEligible ([math]::Round(100*$_.IncomeEligibleFoodInsecure/$totEl,1)) -PassThru } | Sort IncomeEligibleFoodInsecure -desc | Tee-Object -Variable cs | ft -auto | Out-String
$cs | Export-Csv "$out\option2_county_eligibility.csv" -NoTypeInformation
"State: {0:N0} food insecure; {1:N0} ({2:P1}) at or below the SNAP income limit; {3:N0} ({4:P1}) above it." -f $totFI,$totEl,($totEl/$totFI),($totFI-$totEl),(1-$totEl/$totFI)

"`n== D. Error-rate cost share: what lowering the rate could save (illustrative) =="
$ben = [double]$ri.Ben26*12
$d = foreach($s in @(@('15% share (10%+ error rate)',0.15),@('10% share (8-9.99%)',0.10),@('5% share (6-7.99%)',0.05),@('0% share (under 6%)',0))){
  [pscustomobject]@{Bracket=$s[0];StateShareOfBenefits=$s[1];AnnualStateCost=[math]::Round($ben*$s[1]);SavingVs15pct=[math]::Round($ben*(0.15-$s[1]))} }
$d | ft -auto | Out-String; $d | Export-Csv "$out\option2_error_rate_costshare.csv" -NoTypeInformation
"Based on June 2026 benefits annualized: `${0:N0}. RI's actual rate/bracket is unverified (press reports ~12.4% FY2025)." -f $ben
