
* ---- Data Import, Cleaning and Merging ---- *

* --- Data Import, Cleaning and Merging: Source Country Characteristics --- *

* -- Cleaning and merging Taiwan data -- *
/*
Data on Taiwan is largely excluded in the World Bank and IMF's databases. For that reason, all data relating to Taiwan's population, GDP, unemployment rate, and inflation rate had to be downloaded separately. The following data is from the Directorate General of Budget, Accounting and Statistics of Taiwan.
*/

* - Nominal GDP and Population data - *
import excel "C:\Users\perry.car\Desktop\ST Data\Taiwan GDP+Pop.xlsx", sheet("Sheet1")
rename A year
rename B Pop
rename E N_GDP
destring year, replace force
destring Pop, replace force
destring N_GDP, replace force
drop if year == .	//Clearing out extra formatting from data pull
keep year Pop N_GDP
codebook
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_GDP+Pop_Clean.dta", replace
clear

* - Unemployment Rate - *
import excel "C:\Users\perry.car\Desktop\ST Data\Taiwan Unemployment.xlsx", sheet("Sheet1")
rename A year
rename B Unem
destring year, replace force
destring Unem, replace force
drop if year == .	//Clearing out extra formatting from data pull
codebook
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_Unem_Clean.dta", replace
clear

* - CPI - *
import excel "C:\Users\perry.car\Desktop\ST Data\Taiwan CPI.xlsx", sheet("Sheet1")
rename A year
rename N CPI
destring year, replace force
destring CPI, replace force
drop if year == .	//Clearing out extra formatting from data pull
keep year CPI
codebook
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_CPI_Clean.dta", replace
clear

* - Merging GDP+Pop, Unem, CPI files - *
use "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_GDP+Pop_Clean.dta"
merge m:1 year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_Unem_Clean.dta"
keep if _merge == 3
merge m:1 year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_CPI_Clean.dta", nogen
keep if _merge == 3
drop _merge

* - Creating Real GDP per Capita and Inflation variables - *
tsset year
g double Inf = (CPI - L.CPI)/L.CPI*100
g double R_GDP = (N_GDP/CPI)*100
g double PerCap = R_GDP/Pop
drop N_GDP		//No longer needed now that R_GDP is created
drop CPI		//No longer needed now that Inf and R_GDP are created
g country = "Taiwan"	//Need in order to merge with other data
order country year R_GDP Pop Inf Unem PerCap
drop if year > 2019		//Removing excess years, only need 2003-2019 now that Inf is made
drop if year < 2003
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_Merged_Clean.dta", replace
clear

* -- Cleaning and merging other source country data -- *
/*
Focusing on merging World Bank and IMF data on the other 14 source countries' unemployment, inflation, population and GDP data. 
*/

* - Reorganizing GDP and Inflation data - *
import excel "C:\Users\perry.car\Desktop\ST Data\World GDP+Inf.xlsx", sheet("Sheet1") firstrow
/*
When using the first row as headers for World Bank data, years will be formatted like "YR2003".
*/
rename SeriesCode series	//Easier to use rather than series name when reshaping wide
rename CountryName country
drop CountryCode	//Code only applies to World Bank data
drop SeriesName		//Needs to be dropped in order to reshape wide later
reshape long YR, i(country series) j(year)
destring YR, replace ignore("..")	//Clears any missing values
replace series = subinstr(series, ".","",.)	//Periods need to be removed in order to use series codes as variable names
reshape wide YR, i(country year) j(series) string
rename YRFPCPITOTLZG Inf
rename YRNYGDPMKTPKN R_GDP
order country year Inf R_GDP

/*
Japan's inflation data is in dataset. Need to repeat this inflation data across all other source countries' observations, then remove Japan's observations afterwards.
*/
local base "Japan"
bysort year: egen J_Inf = max(cond(country=="`base'", Inf, .))
recast double J_Inf
drop if country == "Japan"

*Standardizing country names across datasets to match JNTO, going one-by-one, World Bank
replace country = "Australia" if country == "Australia"
replace country = "Canada" if country == "Canada"
replace country = "China" if country == "China"
replace country = "France" if country == "France"
replace country = "Hong Kong" if country == "Hong Kong SAR, China"
replace country = "Indonesia" if country == "Indonesia"
replace country = "Malaysia" if country == "Malaysia"
replace country = "Philippines" if country == "Philippines"
replace country = "Singapore" if country == "Singapore"
replace country = "South Korea" if country == "Korea, Rep."
replace country = "Thailand" if country == "Thailand"
replace country = "UK" if country == "United Kingdom"
replace country = "USA" if country == "United States"
replace country = "Vietnam" if country == "Viet Nam"

sort country year
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_GDP+Inf_Clean.dta", replace
clear

* - Reorganizing Pop data - *
/*
Pulled from IMF database. First row lists only the years, where the years are numeric values; if first row imported as header, years will be lost
*/
import excel "C:\Users\perry.car\Desktop\ST Data\World Pop.xlsx", sheet("Sheet1")
rename A country

ds country, not				//Listing other variables, which would normally be years
local yearvars `r(varlist)' //Storing previous list as year variables
foreach v of local yearvars {
    * Get year from first row of column
    local yr = `v'[1]

    * Renaming columns y[year], i.e. y2003; although years are numeric values, data type still string
    rename `v' y`yr'
}

drop in 1	//Delete row of years
drop in 15 	//Three extra rows at bottom
drop in 15
drop in 15
reshape long y, i(country) j(year)
drop if year > 2019		//Removing extra years, only need 2003-2019
drop if year < 2003
rename y Pop
destring Pop, replace

*Standardizing country names across datasets to match JNTO, going one-by-one, IMF
replace country = "Australia" if country == "Australia"
replace country = "Canada" if country == "Canada"
replace country = "China" if country == "China, P.R.: Mainland"
replace country = "France" if country == "France"
replace country = "Hong Kong" if country == "China, P.R.: Hong Kong"
replace country = "Indonesia" if country == "Indonesia"
replace country = "Malaysia" if country == "Malaysia"
replace country = "Philippines" if country == "Philippines"
replace country = "Singapore" if country == "Singapore"
replace country = "South Korea" if country == "Korea, Rep. of"
replace country = "Thailand" if country == "Thailand"
replace country = "UK" if country == "United Kingdom"
replace country = "USA" if country == "United States"
replace country = "Vietnam" if country == "Vietnam"

save "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_Pop_Clean.dta", replace
clear

* - Reorganizing Unem data - *
/*
Following extraction is also from World Bank. Data cleaning process similar to GDP and inflation data, only there is no need to reshape wide.
*/ 
import excel "C:\Users\perry.car\Desktop\ST Data\World Unem.xlsx", sheet("Sheet1") firstrow
drop SeriesCode		//No need to keep
rename CountryName country
drop CountryCode	//Code only applies to World Bank data
drop SeriesName		//No need to keep
drop in 15			//Four extra rows at bottom
drop in 15
drop in 15
drop in 15

/*
There are missing values in data listed as ".." causing certain variables to be strings instead of numeric. Following macros replaces ".." and turns affected variables to numeric.
*/
ds, has(type string)
local svars `r(varlist)'
foreach v of local svars {
    replace `v' = "" if `v' == ".."
}

destring YR*, replace
reshape long YR, i(country) j(year)
rename YR Unem

*Standardizing country names across datasets to match JNTO, going one-by-one, World Bank
replace country = "Australia" if country == "Australia"
replace country = "Canada" if country == "Canada"
replace country = "China" if country == "China"
replace country = "France" if country == "France"
replace country = "Hong Kong" if country == "Hong Kong SAR, China"
replace country = "Indonesia" if country == "Indonesia"
replace country = "Malaysia" if country == "Malaysia"
replace country = "Philippines" if country == "Philippines"
replace country = "Singapore" if country == "Singapore"
replace country = "South Korea" if country == "Korea, Rep."
replace country = "Thailand" if country == "Thailand"
replace country = "UK" if country == "United Kingdom"
replace country = "USA" if country == "United States"
replace country = "Vietnam" if country == "Viet Nam"

save "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_Unem_Clean.dta", replace
clear

* - Merging GDP+Inf, Pop, Unem files - *
use "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_GDP+Inf_Clean.dta"
merge m:m country year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_Unem_Clean.dta"
keep if _merge == 3
drop _merge
merge m:m country year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_Pop_Clean.dta"
keep if _merge == 3
drop _merge
describe


* - Resorting variables afterwards - *
g double PerCap = R_GDP/Pop
order country year R_GDP Pop Inf Unem PerCap J_Inf
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_Merged_Clean.dta", replace
clear

* -- Appending Taiwan and World data; finalizing variables -- *

* - Appending datasets - *
use "C:\Users\perry.car\Desktop\ST Data\Cleaned\World\World_Merged_Clean.dta"
append using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Taiwan\Taiwan_Merged_Clean.dta"

* - Extending J_Inf data to Taiwan's observations - *
preserve
	keep year J_Inf
	rename J_Inf J_Inf_E
	duplicates drop year, force
	tempfile ExtendingToTaiwan
	save `ExtendingToTaiwan'
restore
merge m:1 year using `ExtendingToTaiwan'
sort country year
drop _merge J_Inf
rename J_Inf_E J_Inf

* - Creating Dif_Inf - *
g Dif_Inf = J_Inf - Inf
recast double Dif_Inf
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\Characteristics_Clean.dta", replace
clear

* --- Data Import, Cleaning and Merging: Trade Data --- *
/*
Import export data already appended outside of STATA, only need to import and clean one file.
*/
* -- Importing and reshaping data -- *
import excel "C:\Users\perry.car\Desktop\ST Data\X+M.xlsx", sheet("Sheet1") firstrow
rename Period year
rename ReporterDesc country
keep year country FlowCode PartnerDesc PrimaryValue
g FlowVars = FlowCode + "_" + PartnerDesc
drop FlowCode PartnerDesc
reshape wide PrimaryValue, i(year country) j(FlowVars) string
rename PrimaryValueM_Japan M_J
rename PrimaryValueM_World M_W
rename PrimaryValueX_Japan X_J
rename PrimaryValueX_World X_W

* -- Creating share variables -- *
g S_M = M_J/M_W*100		//Share of imports from Japan
g S_X = X_J/X_W*100		//Share of exports from Japan
recast double S_M S_X
order country year M_J M_W S_M X_J X_W S_X
sort country year

* -- Standardizing country names -- *
replace country = "Australia" if country == "Australia"
replace country = "Canada" if country == "Canada"
replace country = "China" if country == "China"
replace country = "France" if country == "France"
replace country = "Hong Kong" if country == "China, Hong Kong SAR"
replace country = "Indonesia" if country == "Indonesia"
replace country = "Malaysia" if country == "Malaysia"
replace country = "Philippines" if country == "Philippines"
replace country = "Singapore" if country == "Singapore"
replace country = "South Korea" if country == "Rep. of Korea"
replace country = "Thailand" if country == "Thailand"
replace country = "UK" if country == "United Kingdom"
replace country = "USA" if country == "USA"
replace country = "Vietnam" if country == "Viet Nam"

* Data under "Other Asia, nes" is effectively only for Taiwan
replace country = "Taiwan" if country == "Other Asia, nes"	

save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\X+M_Clean.dta", replace
clear


* --- Data Import, Cleaning and Merging: Exchange Rates --- *
/*
Data pulled from two different databases in the IMF: IFS and Exchange Rate Report Wizard. Data for France needed to be collected separately from the ERRW.
*/

* -- France Data -- *

* - Importing and cleaning - *
import excel "C:\Users\perry.car\Desktop\ST Data\USD-FrenchEuro.xlsx", sheet("Sheet1")
rename A date
rename B USD_E
keep date USD_E
destring USD_E, replace force
drop if USD_E == .

* - Changing exchange rate to Euro/USD, to match IFS pull - *
g E_USD = 1/USD_E
recast double E_USD

* - Changing data to monthly frequency, instead of daily - *
/* 
Date is currently written as a nine-digit string, where the first two digits are the day, next three are the month, last four are the year. Need to break up string into just [month][year].
*/
g m_yr = substr(date, 3, .)				//month+year
bysort m_yr: egen m_ER = mean(E_USD)	//average monthly exchange rate
keep m_yr m_ER
g country = "France"
duplicates drop m_yr, force
g month = lower(substr(m_yr, 1, 3))
g year = substr(m_yr, 4, .)
drop m_yr
order country m_ER month year
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\ER\France_Clean.dta", replace
clear

* -- World Data -- *

* - Importing and reshaping - *
import excel "C:\Users\perry.car\Desktop\ST Data\NatCurr-USD.xlsx", sheet("Sheet1")
drop in 1 //Extra formatting in row, now first row contains month+year data
rename A country
/*
Turning month+year data into headers. Need to remove spaces in each string in order to turn data into headers.
*/
ds country, not				
local monthyr `r(varlist)' 
foreach v of local monthyr { 
	local myr = `"`=`v'[1]'"' 
	local myr = subinstr("`myr'"," ","",.) 
	rename `v' y`myr'
}

drop in 1
destring y*, replace

reshape long y, i(country) j(date) string
g month = lower(substr(date, 1, 3))
g year = substr(date, 4, .)
drop date
rename y m_ER
order country m_ER month year
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\ER\World_Clean.dta", replace
clear

* -- Creating final ER dataset -- *

* - Appending France and World datasets - *
use "C:\Users\perry.car\Desktop\ST Data\Cleaned\ER\World_Clean.dta"
append using "C:\Users\perry.car\Desktop\ST Data\Cleaned\ER\France_Clean.dta"

* - Turning all exchange rates from NatCurr/USD to Yen/NatCurr - *
local base "Japan"
bysort month year: egen J_ER = max(cond(country=="`base'", m_ER, .))
recast double J_ER
g yen_NC = J_ER/m_ER
recast double yen_NC
drop m_ER
drop J_ER
drop if country == "Japan"

* - Creating variables for average yearly ERs and their SD - *
bysort country year: egen ER = mean(yen_NC)
bysort country year: egen SD = sd(yen_NC)
recast double ER
recast double SD
drop month
drop yen_NC
duplicates drop country year, force
destring year, replace

*Standardizing country names across datasets to match JNTO, going one-by-one, IMF
replace country = "Australia" if country == "Australia"
replace country = "Canada" if country == "Canada"
replace country = "China" if country == "China, P.R.: Mainland"
replace country = "France" if country == "France"
replace country = "Hong Kong" if country == "China, P.R.: Hong Kong"
replace country = "Indonesia" if country == "Indonesia"
replace country = "Malaysia" if country == "Malaysia"
replace country = "Philippines" if country == "Philippines"
replace country = "Singapore" if country == "Singapore"
replace country = "South Korea" if country == "Korea, Rep. of"
replace country = "Thailand" if country == "Thailand"
replace country = "UK" if country == "United Kingdom"
replace country = "USA" if country == "United States"
replace country = "Vietnam" if country == "Vietnam"
replace country = "Taiwan" if country == "Taiwan Province of China"

sort country year
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\ER_Clean.dta", replace
clear


* --- Data Import, Cleaning and Merging: Oil --- *
import excel "C:\Users\perry.car\Desktop\ST Data\Oil.xlsx", sheet("Sheet1") 
rename C year
rename D oil
drop in 1
destring year oil, replace
drop if year <2003
drop if year >2019
keep year oil
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\Oil_Clean.dta", replace
clear

* --- Data Import, Cleaning and Merging: JNTO + Merging Altogether --- *
/*
JNTO data converted from PDF report to Excel file; cleared extra rows and appended file in Excel.
*/

* -- Cleaning and removing extra columns and rows -- *
import excel "C:\Users\perry.car\Desktop\ST Data\JNTO.xlsx", sheet("Sheet1") firstrow
rename Country country
rename Year year
keep country year TouristA TouristPC
order country year TouristA TouristPC
sort country year
rename TouristA arr
rename TouristPC PC_arr
save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\JNTO_Clean.dta", replace
clear

* -- Merging other files and creating flow variables -- *
/*
It's important to create these variables before merging with JNTO, as JNTO only includes years 2004 onwards. 2003 is need to create the change variables for 2004, which all other datasets have. Thus before merging with JNTO dataset, need to create flow variables, drop 2003, then merge.
*/

* - Merging Characteristics, ER, X+M, Oil - *
use "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\Characteristics_Clean.dta"
merge m:m country year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\ER_Clean.dta"
drop _merge		//All observations matched
merge m:m country year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\X+M_Clean.dta"
drop _merge		//All observations matched
merge m:1 year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\Oil_Clean.dta"
drop _merge		//All observations matched
sort country year

* - Creating percent change (PC_) and change (C_) variables - *
encode country, gen(code)
xtset code year
g C_Unem = Unem - L.Unem
g PC_PerCap = (PerCap - L.PerCap)/L.PerCap*100
g C_Inf = Inf - L.Inf
g C_J_Inf = J_Inf - L.J_Inf
g C_Dif_Inf = Dif_Inf - L.Dif_Inf
g PC_ER = (ER - L.ER)/L.ER*100
g PC_SD = (SD - L.SD)/L.SD*100
g C_S_M = S_M - L.S_M
g C_S_X = S_X - L.S_X
g C_oil = oil - L.oil
g PC_oil = (oil - L.oil)/L.oil*100
recast double C_*
recast double PC_*

* - Clearing non-standardized variables; dropping 2003; reordering - *
drop R_GDP Pop PerCap ER SD M_J M_W X_J X_W
drop if year == 2003
order country code year Unem Inf J_Inf Dif_Inf S_M S_X oil C_* PC_*

* - Creating indicator for +/- change in ER & SD; variables for neg and pos values of ER & SD - *
* Important for accounting for asymmetric responses
g sign_ER = PC_ER > 0
g sign_SD = PC_SD > 0
g double ER_Apprn = min(PC_ER, 0)
g double ER_Depr = max(PC_ER, 0)
g double SD_Dec = min(PC_SD, 0)
g double SD_Inc = max(PC_SD, 0)

* -- Merging final dataset -- *
merge m:m country year using "C:\Users\perry.car\Desktop\ST Data\Cleaned\Merge with JNTO\JNTO_Clean.dta"
list if _merge == 1		//Vietnam not listed explicitly in JNTO data for 2004 & 2005
keep if _merge == 3
drop _merge
sort code year

* - Replacing missing 2007 data for PC_arr - *
g double PC_arr_calc = round(100*((arr/L.arr) - 1),0.1) 	//Rounded the same way JNTO data rounded
replace PC_arr = PC_arr_calc if missing(PC_arr)
drop PC_arr_calc

* - Creating indicator for +/- change in arrivals, important for logit - *
g sign_arr = PC_arr > 0

*Labeling variables for better summary tables
label variable PC_arr "%Δ Tourist Arrivals"
label variable PC_ER "%Δ Exchange Rate"
label variable PC_SD "%Δ Std. Dev"
label variable S_M "Share Imports"
label variable S_X "Share Exports"
label variable C_S_M "Δ Share Imports"
label variable C_S_X "Δ Share Exports"
label variable J_Inf "Inf (Japan)"
label variable Inf "Inf (Source Country)"
label variable Unem "Unem"
label variable C_Unem "Δ Unem"
label variable oil "Oil Price (USD/m^3)"
label variable PC_oil "%Δ Oil Price"
label variable sign_ER "Yen"
label variable sign_SD "Volatility"
label variable ER_Apprn "Yen Appreciation"
label variable ER_Depr "Yen Depreciation"
label variable SD_Dec "Volatility Decr."
label variable SD_Inc "Volatility Incr."

*Defining values for +/- changes in ER and SD
label define ER_L 0 "Appr'n" 1 "Depr."
label values sign_ER ER_L
label define SD_L 0 "Dec" 1 "Inc"
label values sign_SD SD_L

save "C:\Users\perry.car\Desktop\ST Data\Cleaned\Final_Clean.dta", replace
clear


* ---- Running FE Regressions ---- * 
use "C:\Users\perry.car\Desktop\ST Data\Cleaned\Final_Clean.dta"
xtset code year

* --- Running FE Regressions: Symmetric model --- *
xtreg PC_arr PC_ER PC_SD PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
vif, uncentered	
ereturn list

* --- Running FE Regressions: Asymmetric model --- *
xtreg PC_arr i.sign_ER##c.PC_ER i.sign_SD##c.PC_SD PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
vif, uncentered 
ereturn list

*xtreg PC_arr ER_* SD_* PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
*vif, uncentered 	

xtreg PC_arr i.sign_ER##c.PC_ER PC_SD PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
vif, uncentered 
ereturn list

*xtreg PC_arr ER_* PC_SD PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
*vif, uncentered		

*xtreg PC_arr PC_ER i.sign_SD##c.PC_SD PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
*vif, uncentered 

*xtreg PC_arr PC_ER SD_* PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, fe vce(cluster code)
*vif, uncentered		

* --- Running FE Regressions: Logit --- *
clogit sign_arr PC_ER PC_SD PC_PerCap J_Inf Inf C_Unem C_S* PC_oil, group(code) robust
vif, uncentered
ereturn list	
