**[View the project site](https://evelinortiz-munoz-code.github.io/finalproject/)**


# Problem Definition
Food insecurity in Rhode Island has risen steadily and persistently remains above pre-pandemic levels. According to the Rhode Island Community Food Bank's 2025 Report, food insecurity affects one in three Rhode Island households, and remains higher than pre-pandemic levels (Rhode Island Community Food Bank, 2025). Between July 2025 and August 2026, Rhode Island's SNAP participation fell by 18.5%, or about 26,000 participants. This is roughly $6 million less in food benefits each month statewide (Brown Daily Herald, 2026). With food insecurity in Rhode Island projected to worsen amid rising grocery prices and federal cuts to SNAP, the state government should pursue measures that protect food access, particularly for communities affected by SNAP loss. 
	
**Audience:** Executive Office of Health and Human Services


# Background Summary 
Household budgets are under added strain from rising grocery prices, which have outpaced general inflation in recent years (USDA Economic Research Service, 2025). Low-income households spend a larger share of their income on food, so they have the least room to absorb these increases and often cut back on quantity or quality, or skip meals.

Federal disruptions and legislation considerably impact food access for Rhode Islanders. During the federal government shutdown in November 2025, more than 102,000 Rhode Islanders sought food assistance from the Rhode Island Community Food Bank. At the same time, federal changes to the Supplemental Nutrition Assistance Program (SNAP) are shrinking the main safety net against hunger. The 2025 federal reconciliation law (Pub. L. 119-21) tightened work requirements and eligibility rules and shifted more administrative and benefit costs to states (Congressional Budget Office, 2025). 

Because SNAP benefits are spent at local grocers and retailers, the loss also reduces local economic activity. It places more demand on food pantries and charitable networks that are already stretched. These trends point to the need for state-level measures that protect food access, especially for the communities most affected by SNAP loss. Without intervention, communities that lose SNAP benefits, including low-income families, seniors, and people with disabilities, will face growing gaps in food access. The state government has tools to respond. It could supplement benefits, ease administrative barriers to enrollment, and fund local food access programs. 

**National Conference of State Legislatures: 2026 SNAP and Food Security Legislative Trends Report**

<img width="1116" height="1102" alt="image" src="https://github.com/user-attachments/assets/ec615bd2-9766-4862-acf2-1fe313ac1a69" />



## Key Federal Legislation
HR1 has implemented the following provisions: 

- Administrative cost share rises from 50% to 75% state, starting FY2027 (Oct. 1, 2026)
- State share of benefit costs by payment error rate: 0% (under 6%), 5% (6–7.99%), 10% (8–9.99%), 15% (10%+), starting FY2028
- Wider work requirements and narrower eligibility for some noncitizens and exemption groups

# Data Section

SNAP Persons June 2026: 
- Retrieved: October 13th, 2026
- Link: https://www.fna.usda.gov/pd/supplemental-nutrition-assistance-program-snap
- Method: Download from USDA website under "State Level Participation & Benefits"

SNAP Benefits June 2026: 
- Retrieved: October 13th, 2026
- Link: https://www.fna.usda.gov/pd/supplemental-nutrition-assistance-program-snap
- Method: Download from USDA website under "State Level Participation & Benefits"

FY26 & FY 25: 
- Retrieved: October 13th, 2026
- Link: https://www.fna.usda.gov/pd/supplemental-nutrition-assistance-program-snap
- Method: Download from USDA website under "National and/or State Level Monthly and/or Annual Data," and download the zip folder "FY 69 through FY 26"

Food Insecurity in Rhode Island 2024 (Feeding America
- Retrieved: October 14th, 2026
- Link: https://map.feedingamerica.org/district/2023/overall/rhode-island/district/02
- Method: Complete data request form to receive dataset from Feeding America
- Map the Meal Gap, 2009–2024. This is Feeding America's county-level food insecurity data for 16 years, so it gives a long baseline.

Note: USDA has cancelled their collection of food insecurity data, follow up with Feeding America's data

Qualitative Data
- Policy documents. These are the three option one-pagers, the RI Community Food Bank 2025 report, the RI Food Policy Council 2003–2024 report, and the NCSL state-action image.

# Data Analysis
Compares RI against the other states (difference-in-differences style).
- Rank all states by the change in persons and in benefits.
- Compare RI with the New England states and with states of similar size.
- This tests whether RI's drop is policy-driven or part of a broader trend. 
- Main Takeaway: If RI fell far more than its peers, state administration (processing delays, recertification) is a likelier cause than federal rules alone. That favors Option 2.

# Policy Options
- ## Option 1: State-Funded SNAP Supplement
- ## Option 2: Strengthen Enrollment, Retention, and Access to Existing Benefits
- ## Option 3: Expand Local Food Access Through Food Banks, Pantries, and Healthy Food Incentives

## Criteria
- Maximizes food access 
- Minimizes government/administrative cost
- Minimizes food access disparities
- Speed of impact
- Minimizes community resource burden

# Recommendation
I recommend pursuing Option 2: Enrollment and Retention, which primarily seeks to recover eligible SNAP beneficaries into the program. This measure is the most cost-effective, however it is unclear how many people it would reach. As such, Option 2 works best in coordination and balanced with Option 3, which extends food access efforts outside SNAP eligible households. Policymakers should be cautious of adding burden onto community resources.


# Short Text Analysis Assignment 10/29
- Selected 25 documents on food access and SNAP benefits in Rhode Island
- Coded the 25 documents by hand and categorized them by publisher type 
- Dictionary method: made keyword lists for each category so that agent coded the documents accordingly 
- Discussion: For the most part, the AI agent was able to code the documents into the correct categories by the following publisher type categories: news organizations, community organizations, government agencies, and education institutions. However, the first attempt resulted in about 12 uncoded documents. I had to continuously revise the keywords list to further specify the categories. If anything, I didn't expect how much precision and clarification would be necessary for the keywords. It was also easy for the AI agent to mix up some of the categories, especially with certain food banks and government agencies. The dictionary method is helpful for perusing through large sets of documents, however it is essential to write clear keywords for each category. 



# Reproducing the Analysis

This section explains how to rebuild the numbers, charts, and report PDFs in `analysis/` from the data in `data/`. It describes what the repository actually contains, including the gaps, so you know what can and cannot be rerun.

## Requirements

| Tool | Needed for |
|---|---|
| Windows with PowerShell 5.1 | All `.ps1` scripts (paths are relative to the repo, so run them from any folder) |
| Microsoft Excel (desktop) | Reading the `.xlsx` inputs through COM: `option1_analysis.ps1`, `build_county_map.ps1`, `extract_ri_county_trend.ps1`. Skip these if you reuse the committed CSVs |
| Microsoft Edge at `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe` | Printing the report PDFs (the path is hardcoded in the build scripts) |


## Inputs

All raw inputs are in `data/`:

- `snap_personsjune2026.csv`, `snap_benefitsjune2026.csv`: USDA state-level SNAP participation and benefits, June 2026 (retrieved Oct 13, 2026).
- `FY25.xlsx`, `FY26.xlsx`: USDA monthly national and state data (retrieved Oct 13, 2026).
- `MMG2026_Data_To_Share.zip`: Feeding America Map the Meal Gap county data, 2019 to 2024 (retrieved Oct 14, 2026).

Retrieval dates, links, and methods are listed under "Data Section" above. USDA tables change when USDA revises them, so a fresh download may not match the figures in this repo. Use the files in `data/` to reproduce the published numbers.

## Run order

Run each command from the repository root. Every step writes into `analysis/`.

**Option 1: state SNAP supplement**
```
powershell -File scripts/option1_analysis.ps1          # needs Excel; writes option1_state_comparison.csv, option1_ri_monthly.csv, option1_backfill_scenarios.csv
powershell -File scripts/build_option1_charts.ps1      # option1_charts.html
powershell -File scripts/build_option1_report.ps1      # option1_report.html and Option1_Analysis_Summary.pdf (needs Edge)
```

**County map** (also produces the county inputs that Options 2 and 3 use)
```
powershell -File scripts/map_scripts/build_county_map.ps1 -CountiesGeoJson <path to a US counties GeoJSON>
```
This needs Excel and a US counties GeoJSON from Census boundaries, which is not in the repo. Its outputs are committed (`analysis/map/ri_county_food_insecurity_2024.csv`, `ri_counties.geojson`, `county_food_insecurity_map.html`), so you can skip this step.

**Option 2: enrollment and retention** (no Excel or network needed)
```
powershell -File scripts/option2_scripts/option2_analysis.ps1
powershell -File scripts/option2_scripts/build_option2_outputs.ps1
```

**Option 3: local food access**
```
powershell -File scripts/option3_scripts/extract_ri_county_trend.ps1   # optional, needs Excel; its output is committed
powershell -File scripts/option3_scripts/option3_analysis.ps1          # no Excel needed
powershell -File scripts/option3_scripts/build_option3_outputs.ps1
```

Option 2 and Option 3 read `analysis/option1_state_comparison.csv` and `analysis/map/ri_county_food_insecurity_2024.csv`, so run Option 1 and the map first if you are rebuilding from raw data. The chart pages and reports are filled from the templates in `scripts/`, so edit a template and rerun its build script instead of editing the generated HTML in `analysis/`.

## Known gaps and limits

- **Hand-entered numbers.** The Rhode Island Community Food Bank figures in `option3_analysis.ps1` are typed in. The 2024 values (84,400 clients a month, 42.2M-meal gap) match the Food Bank's *2024 Status Report on Hunger in Rhode Island* (`qualitative_data/2024_Rhode Island Community Food Bank Report.pdf`). The 102,000 fall 2025 requests and the 2019 and 2023 values come from the project summary `qualitative_data/Food_Insecurity_Rhode_Island.pdf` and were not checked against a full report.
- **Assumptions, not data.** The share of lost participants who turn to pantries (10 to 100%) and the food-dollar stretch (1x to 3x) in Option 3 are scenario inputs set in the scripts.
- **The website is not generated.** `index.html` and `docs/index.html` are written by hand, including the news list, the trend-chart values, and the policy-option ratings. The pages in `docs/` that come from `analysis/` (`option*_charts.html`, `county_food_insecurity_map.html`, the summary PDFs) are copies. After rebuilding, copy the changed files from `analysis/` to `docs/` yourself, or the website will show the old versions.
- **Windows-oriented.** The Excel COM steps and the Edge PDF step do not run on macOS or Linux. The Option 2 and Option 3 analysis scripts need no Excel, but all `.ps1` files were written and tested on Windows PowerShell 5.1.
