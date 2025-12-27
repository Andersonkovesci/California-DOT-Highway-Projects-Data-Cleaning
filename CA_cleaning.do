*CA cleaning 
*Andy Kovesci
*11/14/25
global dropbox "/Users/andersonkovesci/Dropbox/NBER DOT Data"
/*==============================================================================
	Prepare Bidder Data
*=============================================================================*/
/*Bidders are separated into two sheets, 2015-2020 and 2021-2025. There is overlap
between the two sheets, meaning that some projects appear in both. Additionally,
The awarded bidder information is kept separate. */

/*=======================
	Bidders 2015-2020	
=========================*/
import excel "$dropbox/data/CA/CA_req2/CA_bidders_req2/CA_bidders_2015-2020_req2.xlsx", sheet("Bidders") cellrange(A2) firstrow clear
rename ContractNumber project_id
drop if project_id == ""
unique project_id
bysort project_id: gen n = _n 
bysort project_id: gen N = _N
/*Project ID is not unique becasue there are multiple bid rounds for a contract 
if the bids are rejected.*/ 

reshape long BidderNameA BidTotal, i(project_id BODate) j(num)
drop if BidderNameA == "" 
drop n
rename N bid_rounds
tempfile bidders2015_2020
save `bidders2015_2020'

/*=======================
	Bidders 2021-2025	
=========================*/
import excel "$dropbox/data/CA/CA_req2/CA_bidders_req2/CA_bidders_2021-2025_req2.xlsx", sheet("Bidders") cellrange(A2) firstrow clear
rename CONTRACT project_id
bysort project_id BODate: gen n = _n 
bysort project_id BODate: gen N = _N
*Again, project_ID is not unique because of bid rounds. However sometimes there are no bids on the first round. Additionally, there seems to be duplicates of observations. Whether these are duplicates or they reopen the second bid round on the same day, and every bidder bids the exact same amount again is unclear. It is more likely that they are duplicates, and should be dropped.
drop if n > 1
bysort project_id: replace n = _n 
bysort project_id: replace N = _N
replace BidderNameA1 = "TEMP" if BidderNameA1 == "" // this is a placeholder for when obs are dropped after the reshape. We want to keep these obs even though there are no bids.
drop BidderNameA20 BidTotal20 // these are completely empty 

reshape long BidderNameA BidTotal, i(project_id BODate) j(num)
drop if BidderNameA == "" 
replace BidderNameA = "" if BidderNameA == "TEMP"
drop n
rename N bid_rounds

*Bring the two bidder datasets together
append using `bidders2015_2020'
rename BODate bid_dt
rename BidTotal bid_amount
rename BidderNameA bidder_name
bysort project_id bidder_name bid_dt: gen n = _n
drop if n>1 // these are the duplicates
tempfile bidders
save `bidders'

/*=========================
	Award Info 2015-2020	
===========================*/
*we only need awarded bidder and contractnumber from these sheets. All the other 
*infomration is already included in the bidders dataset saved. 
import excel "$dropbox/data/CA/CA_req2/CA_bidders_req2/CA_bidders_2015-2020_req2.xlsx", sheet("Award Information") firstrow clear
rename CONTRACT project_id
rename BidOpen bid_dt
drop if project_id == ""
rename AwardedToName winning_bidder
unique project_id //not unique
bysort project_id: gen n = _n
*im not sure why they include winning bidders for rejected bids, that should not be the case, "winning" bidders that have rejected date should not appear in the bidder dataset becasue they are not actually being awarded the project
drop if RejectedDate != .
keep winning_bidder project_id bid_dt
tempfile awardinfo2015_2020
save `awardinfo2015_2020'

/*=========================
	Award Info 2021-2025	
===========================*/
import excel "$dropbox/data/CA/CA_req2/CA_bidders_req2/CA_bidders_2021-2025_req2.xlsx", sheet("Award Information") firstrow clear
rename CONTRACT project_id
rename BidOpen bid_dt
drop if project_id == ""
rename AwardedToName winning_bidder
drop if RejectedDate != .
keep winning_bidder project_id bid_dt

*bring together the list of awarded bidders and project_ids
append using `awardinfo2015_2020'
bysort project_id: gen n = _n 
drop if n > 1 // dupplicates
drop n
drop if winning_bidder == "" // not useful 

*merge awarded bidders with the bidder info
merge 1:m project_id bid_dt using `bidders' 
drop if _merge == 1
drop _merge
drop num
bysort project_id bid_dt: gen num_bidders = _N

*reformat bid date
format bid_dt %tdCCYY-NN-DD
gen state = "CA"

*trim extra whitespace from strings
ds, has(type string)
foreach v of varlist `r(varlist)'{
	replace `v' = strtrim(`v')
}
*generate the selected indicator
gen selected = 1 if winning_bidder == bidder_name & bidder_name != ""
replace selected = 0 if selected == . 

/*=========================
	Export the Bidder Data
===========================*/
preserve
keep state project_id bid_dt bidder_name bid_amount num_bidders winning_bidder selected
order state project_id bid_dt bidder_name bid_amount num_bidders winning_bidder selected
foreach v of varlist _all{
	quietly count if !missing(`v')
	display "`v' has " r(N) " nonmissing values"
}
export delimited "$dropbox/data/CA/CA_cleaned_data/CA_bids_cleaned.csv", replace
restore
keep if selected == 1
drop state
tempfile bidders_full
save `bidders_full'

/*==============================================================================
	Prepare Projects Data	
==============================================================================*/
*they separated out the completed projects from the active projects. All these projects are completed
import excel "$dropbox/data/CA/CA_req2/CA_costs_req2/CPRA_R044264-091125-CompletedContracts", sheet("Complete_CCA") firstrow clear

rename ContractNumber project_id
rename County county
rename DescOfWork project_description
rename BidOpenDate bid_dt
rename AwardDate award_dt
rename BeginConstrDate construction_start_dt
rename EstCompDate scheduled_completion_dt
rename AcceptanceDate contract_close_dt //this could be a mistake 
rename EngineersEstAmt engineer_estimate_cost
rename BidAmt award_cost
rename ContractorPaidToDateAmt realized_cost
rename RteProj route 

unique(project_id) // project_id is unique

*reformat dates
replace construction_start_dt = "" if construction_start_dt == "NULL"
gen award_dt_numeric = date(award_dt, "MDY")
gen construction_start_dt_numeric = date(construction_start_dt, "MDY")
drop construction_start_dt award_dt
rename construction_start_dt_numeric construction_start_dt
rename award_dt_numeric award_dt
ds *_dt
foreach v of varlist `r(varlist)' {
	format `v' %tdCCYY-NN-DD
}
gen completed = 1 if contract_close_dt <= 24015 // data recieved on Oct 1 2025
replace completed = 0 if contract_close_dt > 24015 & contract_close_dt != . // all are completed but its good to check

*merge in bidders
merge 1:1 project_id using `bidders_full'
keep if _merge != 2
drop _merge

*create mileage from the postmiles
replace PostmileBackwithPrefix = regexr(PostmileBackwithPrefix, "(i?)[A-Z]+", "")
replace PostmileBackwithPrefix = regexr(PostmileBackwithPrefix, " ", "")
destring PostmileBackwithPrefix, gen(postmileback)
gen mileage = round(abs(PostmileAhead1 - postmileback), .001) ///
    if !missing(postmileback, PostmileAhead1)

/*==============
	Add Fips	
================*/
*They abbreviate the counties, so we need to make a dictionary of each county. this dictionary was made using infomration from https://nrm.dfg.ca.gov/FileHandler.ashx?DocumentID=227218
replace county = "Alameda"           if county == "ALA"
replace county = "Alpine"            if county == "ALP"
replace county = "Amador"            if county == "AMA"
replace county = "Butte"             if county == "BUT"
replace county = "Calaveras"         if county == "CAL"
replace county = "Contra Costa"      if county == "CC"
replace county = "Colusa"            if county == "COL"
replace county = "Del Norte"         if county == "DN"
replace county = "El Dorado"         if county == "ED"
replace county = "Fresno"            if county == "FRE"
replace county = "Glenn"             if county == "GLE"
replace county = "Humboldt"          if county == "HUM"
replace county = "Imperial"          if county == "IMP"
replace county = "Inyo"              if county == "INY"
replace county = "Kern"              if county == "KER"
replace county = "Kings"             if county == "KIN"
replace county = "Los Angeles"       if county == "LA"
replace county = "Lake"              if county == "LAK"
replace county = "Lassen"            if county == "LAS"
replace county = "Madera"            if county == "MAD"
replace county = "Mendocino"         if county == "MEN"
replace county = "Merced"            if county == "MER"
replace county = "Mono"              if county == "MNO"
replace county = "Modoc"             if county == "MOD"
replace county = "Monterey"          if county == "MON"
replace county = "Mariposa"          if county == "MPA"
replace county = "Marin"             if county == "MRN"
replace county = "Napa"              if county == "NAP"
replace county = "Nevada"            if county == "NEV"
replace county = "Orange"            if county == "ORA"
replace county = "Placer"            if county == "PLA"
replace county = "Plumas"            if county == "PLU"
replace county = "Riverside"         if county == "RIV"
replace county = "Sacramento"        if county == "SAC"
replace county = "Santa Barbara"     if county == "SB"
replace county = "San Bernardino"    if county == "SBD"
replace county = "San Benito"        if county == "SBT"
replace county = "Santa Clara"       if county == "SCL"
replace county = "Santa Cruz"        if county == "SCR"
replace county = "San Diego"         if county == "SD"
replace county = "San Francisco"     if county == "SF"
replace county = "Shasta"            if county == "SHA"
replace county = "Sierra"            if county == "SIE"
replace county = "Siskiyou"          if county == "SIS"
replace county = "San Joaquin"       if county == "SJ"
replace county = "San Luis Obispo"   if county == "SLO"
replace county = "San Mateo"         if county == "SM"
replace county = "Solano"            if county == "SOL"
replace county = "Sonoma"            if county == "SON"
replace county = "Stanislaus"        if county == "STA"
replace county = "Sutter"            if county == "SUT"
replace county = "Tehama"            if county == "TEH"
replace county = "Trinity"           if county == "TRI"
replace county = "Tulare"            if county == "TUL"
replace county = "Tuolumne"          if county == "TUO"
replace county = "Ventura"           if county == "VEN"
replace county = "Yolo"              if county == "YOL"
replace county = "Yuba"              if county == "YUB"

gen other_location = "Various" if county == "VAR"
replace county = "" if county == "VAR"  
replace county = "" if county == "SCI" // this appears to be a typo
replace county = "" if county == "08" 
replace county = upper(county)

*merge in fips
gen state = "CA"
merge m:1 state county using "$dropbox/data/state_and_county_fips_master"
drop if _merge == 2
drop _merge 


/*===================
	Reformat Routes	
====================*/
*The routes do not include the type of route, so these lists were made using wikepedia
replace route = "" if route == "NULL"
local US "6 50 95 97 101 199 395"
local I "5 8 10 15 40 80 105 110 205 210 215 238 280 305 380 405 505 580 605 680 710 780 805 880 980"
local CA "1 2 3 4 7 9 11 12 13 14 15 16 17 18 19 20 22 23 24 25 26 27 28 29 32 33 34 35 36 37 38 39 41 43 44 45 46 47 48 49 51 52 53 54 55 56 57 58 59 60 61 62 63 64 65 66 67 68 70 71 72 73 74 75 76 77 78 79 81 82 83 84 85 86 87 88 89 90 91 92 93 94 96 98 99 100 102 103 104 107 108 109 110 111 112 113 114 115 116  118 119 120 121 122 123 124 125 126 127 128 129 130 131 132 133 134 135 136 137 138 139 140 142 143 144 145 146 147 148 149 150 151 152 153 154 155 156 158 160 162 163 164 165 166 167 168 169 170 172 173 174 175 177 178 179 180 181 182 183 184 185 186 187 188 189 190 191 192 193 197 198 200 201 202 203 204 207 210 211 213 216 217 218 219 220 221 222 223 227 229 230 232 233 234 235 236 237 238 239 241 242 243 244 245 246 247 249 251 253 254 255 257 258 259 260 261 262 263 265 266 267 269 270 271 273 275 276 280 281 282 283 284 299 330 317 380 710 905"

local route_types "CA I US"
foreach r of local route_types{
	foreach i of local `r'{
		replace route = "`r'" + "-" + "`i'" if route == "`i'"
	}
}
replace route = "Other State Road(s)" if regexm(route, "CA-") == 0 ///
	& regexm(route, "I-") == 0 & regexm(route, "US-") == 0 & route != ""
	
/*=======================
	Export Project Data
========================*/	
*trim extra white space from strings
ds, has(type string)
foreach v of varlist `r(varlist)'{
	replace `v' = strtrim(`v')
}

*generate missing variables
gen lanes = ""
gen actual_completion_dt = ""
gen time_variant_bid = ""
gen bundled_project = 0 

keep state project_id project_description county fips other_location route mileage lanes bid_rounds bid_dt award_dt construction_start_dt scheduled_completion_dt actual_completion_dt contract_close_dt completed num_bidders winning_bidder engineer_estimate_cost award_cost realized_cost time_variant_bid bundled_project 

order state project_id project_description county fips other_location route mileage lanes bid_rounds bid_dt award_dt construction_start_dt scheduled_completion_dt actual_completion_dt contract_close_dt completed num_bidders winning_bidder engineer_estimate_cost award_cost realized_cost time_variant_bid bundled_project 


export delimited "$dropbox/data/CA/CA_cleaned_data/CA_projects_cleaned.csv", replace

*count observations
foreach v of varlist _all{
	quietly count if !missing(`v')
	display "`v' has " r(N) " nonmissing values"
}
