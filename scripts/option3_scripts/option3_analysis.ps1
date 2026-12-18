# Option 3 (expand local food access) analysis.
# Inputs (all committed): analysis/option1_state_comparison.csv, analysis/map/ri_county_food_insecurity_2024.csv,
#   analysis/option3/ri_county_food_insecurity_2019_2024.csv. No Excel or network needed.
# Run: powershell -File scripts/option3_scripts/option3_analysis.ps1
$root = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent; $out = Join-Path $root 'analysis\option3'
# Food Bank figures. 84,400 clients a month (2024) and the 42.2M-meal gap (2024) are from the Rhode Island Community Food Bank 2024 Status Report on Hunger (qualitative_data/2024_Rhode Island Community Food Bank Report.pdf). The 102,000 fall 2025 requests, and the 2019/2023 values, come from the project summary qualitative_data/Food_Insecurity_Rhode_Island.pdf and are not independently verified (the report gives 77,600 monthly clients for 2023, not the 75,000 listed here, which the analysis does not use).
$FB = @{ClientsPerMonth2024=84400; RecordRequestsFall2025=102000; MealGap2024=42200000; MealGap2019=11300000; ClientsPerMonth2019=53000; ClientsPerMonth2023=75000}
$ri = Import-Csv "$root\analysis\option1_state_comparison.csv" | ? State -eq 'Rhode Island'
$lostP = [double]$ri.Persons25 - [double]$ri.Persons26; $lostD = [double]$ri.Ben25 - [double]$ri.Ben26; $lostYr = $lostD*12
$t = Import-Csv "$root\analysis\option3\ri_county_food_insecurity_2019_2024.csv" | % {
  $fi=[double]$_.FoodInsecurePersons; [pscustomobject]@{County=$_.County;Year=[int]$_.Year;FI=$fi;Shortfall=[double]$_.AnnualFoodBudgetShortfall;CPM=[double]$_.CostPerMeal
   Meals=[double]$_.AnnualFoodBudgetShortfall/[double]$_.CostPerMeal;Above=$fi*[double]$_.PctFI_AboveSnapThreshold/100;Children=[double]$_.FoodInsecureChildren} }
"== A. State trend, Feeding America (5 counties summed) =="
$trend = foreach($y in 2019..2024){ $g=$t|?{$_.Year -eq $y}
  [pscustomobject]@{Year=$y;FoodInsecurePersons=[math]::Round(($g|measure FI -Sum).Sum);FoodInsecureChildren=[math]::Round(($g|measure Children -Sum).Sum);PersonsAboveSnapLimit=[math]::Round(($g|measure Above -Sum).Sum)
   AnnualFoodBudgetShortfall=[math]::Round(($g|measure Shortfall -Sum).Sum);MealGapMeals=[math]::Round(($g|measure Meals -Sum).Sum);AvgCostPerMeal=[math]::Round((($g|measure Shortfall -Sum).Sum)/(($g|measure Meals -Sum).Sum),2)} }
$trend | ft -auto | Out-String; $trend | Export-Csv "$out\option3_state_trend.csv" -NoTypeInformation
$a=$trend|?{$_.Year -eq 2019}; $b=$trend|?{$_.Year -eq 2024}
"2019 -> 2024: food insecure persons {0:P0}; meal gap (Feeding America method) {1:P0}; shortfall {2:P0}" -f ($b.FoodInsecurePersons/$a.FoodInsecurePersons-1),($b.MealGapMeals/$a.MealGapMeals-1),($b.AnnualFoodBudgetShortfall/$a.AnnualFoodBudgetShortfall-1)
$cpm = $b.AvgCostPerMeal

"`n== B. The SNAP loss in meals =="
$lostMeals = $lostYr/$cpm
"Lost SNAP benefits `${0:N1}M a year (June 2025 -> June 2026) = {1:N1}M meals at `${2} per meal" -f ($lostYr/1e6),($lostMeals/1e6),$cpm
"  = {0:P0} of the 2024 Feeding America meal gap ({1:N1}M) and {2:P0} of the Food Bank's reported gap ({3:N1}M; different method)" -f ($lostMeals/$b.MealGapMeals),($b.MealGapMeals/1e6),($lostMeals/$FB.MealGap2024),($FB.MealGap2024/1e6)

"`n== C. Pantry absorption scenarios (assumptions, not data) =="
$sc = foreach($s in 0.10,0.25,0.50,1.0){ $x=$lostP*$s; $dollars=$lostYr*$s
  [pscustomobject]@{ShareOfLostSnapReplaced=[int](100*$s);ExtraMealsPerYear=[math]::Round($lostMeals*$s);ExtraClientsPerMonth=[math]::Round($x);PctIncreaseOver84400=[math]::Round(100*$x/$FB.ClientsPerMonth2024,1)
   BaselineClientsPerMonth2024=$FB.ClientsPerMonth2024;RecordRequestsFall2025=$FB.RecordRequestsFall2025;TotalClientsPerMonth=[math]::Round($FB.ClientsPerMonth2024+$x);CostAtRetail_1x=[math]::Round($dollars);CostIfFoodStretches2x=[math]::Round($dollars/2);CostIfFoodStretches3x=[math]::Round($dollars/3)} }
$sc | select ShareOfLostSnapReplaced,ExtraMealsPerYear,ExtraClientsPerMonth,PctIncreaseOver84400,TotalClientsPerMonth,CostAtRetail_1x | ft -auto | Out-String; $sc | Export-Csv "$out\option3_absorption_scenarios.csv" -NoTypeInformation
"Record 2025 requests: {0:N0}. Clients per month reach that record if {1:P0} of the lost participants turn to pantries." -f $FB.RecordRequestsFall2025,(($FB.RecordRequestsFall2025-$FB.ClientsPerMonth2024)/$lostP)
"Break-even: Option 3 costs less than a SNAP backfill for the same meals only if food bought through the charitable network stretches further than retail (leverage above 1x). Leverage is not in the data."

"`n== D. County allocation of a hypothetical `$10M under three rules (2024) =="
$c24 = $t|?{$_.Year -eq 2024}; $tFI=($c24|measure FI -Sum).Sum; $tC=($c24|measure Children -Sum).Sum; $tA=($c24|measure Above -Sum).Sum
$alloc = $c24 | % { [pscustomobject]@{County=$_.County;FoodInsecurePersons=$_.FI;FoodInsecureChildren=$_.Children;PersonsAboveSnapLimit=[math]::Round($_.Above)
   Pct_ByPersons=[math]::Round(100*$_.FI/$tFI,1);Pct_ByChildren=[math]::Round(100*$_.Children/$tC,1);Pct_ByAboveSnapLimit=[math]::Round(100*$_.Above/$tA,1)
   Alloc10M_ByPersons=[math]::Round(1e7*$_.FI/$tFI);Alloc10M_ByChildren=[math]::Round(1e7*$_.Children/$tC);Alloc10M_ByAboveSnapLimit=[math]::Round(1e7*$_.Above/$tA)} } | Sort FoodInsecurePersons -desc
$alloc | ft County,FoodInsecurePersons,FoodInsecureChildren,PersonsAboveSnapLimit,Pct_ByPersons,Pct_ByChildren,Pct_ByAboveSnapLimit -auto | Out-String
$alloc | Export-Csv "$out\option3_county_allocation.csv" -NoTypeInformation
"Note: Feeding America computes the county meal gap as a fixed number of meals per food insecure person (about {3:N0} a year), so allocating by meal gap is the same as allocating by persons." -f 0,0,0,($b.MealGapMeals/$b.FoodInsecurePersons)
"State: {0:N0} food insecure; {1:N0} ({2:P1}) above the SNAP income limit and reachable mainly through Option 3." -f $tFI,$tA,($tA/$tFI)
