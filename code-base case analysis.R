
library(readxl)
library(writexl)

#01 Data import ##### 
# Loads the integrated input dataset
total_data <-read_excel("HP_data.xlsx", sheet = "Sheet1")
PUD_data_GBD <- read_excel("HP_data.xlsx",sheet="Sheet2")
total_data1 <- read_excel("HP_data.xlsx",sheet="Sheet3")


#02 Result Matrix Initialization ##### 
# Defines output matrices for global, regional, income-group and country-specific results

total_summary_strategy <- matrix(0,nrow = 185, byrow = TRUE,ncol=179)
result_colnames <- c(
  "num_country","SOC", "country_name", "region", "income_level", "No_intervention","total_GC_cases_noInt", "total_GC_death_noInt", "total_PUD_case_noInt", "total_PUD_death_noInt", "total_cost_noInt", "total_burden_DALY_noInt", "total_DALY_noInt", "total_direct_cost_noInt", "total_indirect_cost_noInt", "total_direct_cost_noInt_dueto_HP", "total_indirect_cost_noInt_dueto_HP",
  "burden_GC_HP_nointervation", "burden_GCdeath_HP_nointervation", "burden_PUD_HP_nointervation", "burden_PUDdeath_HP_nointervation", "burden_HP_DALY_nointervation_undiscounted", "burden_HP_DALY_nointervation_discounted", "infected_rate", NA, NA, NA, NA, NA,
  "20 age","total_GC_cases1","total_GC_death1","total_PUD_case1", "total_PUD_death1","total_cost1","total_burden_DALY11","total_DALY1","cost_effectiveness1","evaluation1","evaluation11","evaluation21",
  "total_GC_cases_Int_dueto_HP1", "total_GC_death_Int_dueto_HP1", "total_PUD_cases_Int_dueto_HP1", "total_PUD_death_Int_dueto_HP1","total_burden_DALY1_Int_dueto_HP1","total_DALY1_Int_dueto_HP1","total_direct_cost_Int_dueto_HP1", "total_indirect_cost_Int_dueto_HP1", "total_direct_cost_Int1", "total_indirect_cost_Int1","direct_cost_intervention1", "indirect_cost_intervention1","eradication_number1", "screening_number1", NA, NA, NA, NA,
  "20+40 age","total_GC_cases2","total_GC_death2","total_PUD_case2", "total_PUD_death2","total_cost2","total_burden_DALY12","total_DALY2","cost_effectiveness2","evaluation2","evaluation12","evaluation22",
  "total_GC_cases_Int_dueto_HP2", "total_GC_death_Int_dueto_HP2", "total_PUD_cases_Int_dueto_HP2", "total_PUD_death_Int_dueto_HP2","total_burden_DALY1_Int_dueto_HP2","total_DALY1_Int_dueto_HP2","total_direct_cost_Int_dueto_HP2", "total_indirect_cost_Int_dueto_HP2", "total_direct_cost_Int2", "total_indirect_cost_Int2","direct_cost_intervention2", "indirect_cost_intervention2","eradication_number2", "screening_number2", NA, NA, NA, NA,
  "20、30、40、50 age","total_GC_cases3","total_GC_death3","total_PUD_case3", "total_PUD_death3","total_cost3","total_burden_DALY13","total_DALY3","cost_effectiveness3","evaluation3","evaluation13","evaluation23",
  "total_GC_cases_Int_dueto_HP3", "total_GC_death_Int_dueto_HP3", "total_PUD_cases_Int_dueto_HP3", "total_PUD_death_Int_dueto_HP3","total_burden_DALY1_Int_dueto_HP3","total_DALY1_Int_dueto_HP3","total_direct_cost_Int_dueto_HP3", "total_indirect_cost_Int_dueto_HP3", "total_direct_cost_Int3", "total_indirect_cost_Int3","direct_cost_intervention3", "indirect_cost_intervention3","eradication_number3", "screening_number3", NA, NA, NA, NA,
  "40 age","total_GC_cases4","total_GC_death4","total_PUD_case4", "total_PUD_death4","total_cost4","total_burden_DALY14","total_DALY4","cost_effectiveness4","evaluation4","evaluation14","evaluation24",
  "total_GC_cases_Int_dueto_HP4", "total_GC_death_Int_dueto_HP4", "total_PUD_cases_Int_dueto_HP4", "total_PUD_death_Int_dueto_HP4","total_burden_DALY1_Int_dueto_HP4","total_DALY1_Int_dueto_HP4","total_direct_cost_Int_dueto_HP4", "total_indirect_cost_Int_dueto_HP4", "total_direct_cost_Int4", "total_indirect_cost_Int4","direct_cost_intervention4", "indirect_cost_intervention4","eradication_number4", "screening_number4", NA, NA, NA, NA,
  "40+50 age","total_GC_cases5","total_GC_death5","total_PUD_case5", "total_PUD_death5","total_cost5","total_burden_DALY15","total_DALY5","cost_effectiveness5","evaluation5","evaluation15","evaluation25",
  "total_GC_cases_Int_dueto_HP5", "total_GC_death_Int_dueto_HP5", "total_PUD_cases_Int_dueto_HP5", "total_PUD_death_Int_dueto_HP5","total_burden_DALY1_Int_dueto_HP5","total_DALY1_Int_dueto_HP5","total_direct_cost_Int_dueto_HP5", "total_indirect_cost_Int_dueto_HP5", "total_direct_cost_Int5", "total_indirect_cost_Int5","direct_cost_intervention5", "indirect_cost_intervention5","eradication_number5", "screening_number5", NA, NA, NA, NA
)
colnames(total_summary_strategy)<- result_colnames


differ_screen_rownames <- c("No screen","UBT,20 age","UBT,20+40ages","UBT,20,30,40 and 50ages","UBT,40ages","UBT,40+50ages","SAT,20 age","SAT,20+40ages","SAT,20,30,40 and 50ages","SAT,40ages","SAT,40+50ages",
                            "UBT+SAT,20 age","UBT+SAT,20+40ages","UBT+SAT,20,30,40 and 50ages","UBT+SAT,40ages","UBT+SAT,40+50ages","SAT+UBT,20 age","SAT+UBT,20+40ages","SAT+UBT,20,30,40 and 50ages","SAT+UBT,40ages","SAT+UBT,40+50ages")

#Table 2. Economic evaluation of global H. pylori screening and eradication strategies in the 2024 20-year-old cohort
Table2_Economic_evaluation_global <- matrix(0, nrow = 21, ncol = 6, byrow = TRUE)
colnames(Table2_Economic_evaluation_global) <- c("Total costs","intervention costs","Incremental costs","total_DALYs discounted","Incremental DALYs","ICER")
rownames(Table2_Economic_evaluation_global) <- differ_screen_rownames

#Storage matrix for calculating detailed costs
Appendix_7.10_global_economic_burden_intervention_cost <- matrix(0, nrow = 21, ncol = 5, byrow = TRUE)
colnames(Appendix_7.10_global_economic_burden_intervention_cost) <- c("direct_cost_burden_HP","indirect_cost_burden_HP","total_cost_burden_HP","direct_cost_intervention_HP","indirect_cost_intervention_HP")
rownames(Appendix_7.10_global_economic_burden_intervention_cost) <- differ_screen_rownames

#Table 1. Health impact of H. pylori screening and eradication strategies on global lifetime all-cause burden of gastric cancer (GC) and peptic ulcer disease (PUD) in the 2024 20-year-old cohort
Table1_Health_impact <- matrix(0, nrow = 21, ncol = 10, byrow = TRUE)
colnames(Table1_Health_impact) <- c("GC cases","GC reduction","GCdeaths cases","GCdeaths reduction","PUD cases","PUD reduction","PUDdeaths cases","PUDdeaths reduction","DALYs","DALYs reduction")
rownames(Table1_Health_impact) <- differ_screen_rownames

#Appendix 7.3 Global lifetime disease burden of all-cause GC and PUD averted by screening and eradication in the 2024 cohort of 20-year-olds
Appendix_7.3_Global_lifetime_disease_burden_averted <- matrix(0, nrow = 20,ncol = 5, byrow = TRUE)
colnames(Appendix_7.3_Global_lifetime_disease_burden_averted) <- c("GC cases","GCdeaths cases","PUD cases","PUDdeaths cases","DALYs")
rownames(Appendix_7.3_Global_lifetime_disease_burden_averted) <- differ_screen_rownames[-1]

#Appendix 7.5 Global number needed to screen (NNS) to avert a single case, death, and DALY through H. pylori Screening and Eradication in the 2024 cohort of 20-year-olds
Appendix_7.5_NNS <- matrix(0, nrow = 8,ncol = 5, byrow = TRUE)
colnames(Appendix_7.5_NNS) <- c("GC cases","GCdeaths cases","PUD cases","PUDdeaths cases","DALYs")
rownames(Appendix_7.5_NNS) <- differ_screen_rownames[c(2,5,7,10,12,15,17,20)]

#7.6 Number needed to screen (NNS) to avert a single case, death, and DALY though screening (UBT1) and eradication at ages 40, by WHO region and World Bank income group
Appendix_7.6_NNS_ages40_UBT <- matrix(0, ncol = 10, nrow = 5, byrow = T)
colnames(Appendix_7.6_NNS_ages40_UBT) <- c("AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")
rownames(Appendix_7.6_NNS_ages40_UBT) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")

#The average cost per person and DALY averted per person under different intervention methods, according to WHO region
differ_screen_WHO_region_discounted_DALY_cost_HPburden <- matrix(0, nrow = 24, ncol = 17, byrow = TRUE)
colnames(differ_screen_WHO_region_discounted_DALY_cost_HPburden) <- c("discounted_cost_HP","discounted_DALY_HP","20 age","discounted_cost_HP","discounted_DALY_HP","20+40 age","discounted_cost_HP","discounted_DALY_HP","20、30、40、50 age","discounted_cost_HP","discounted_DALY_HP","40 age","discounted_cost_HP","discounted_DALY_HP","40+50 age","discounted_cost_HP","discounted_DALY_HP")
rownames(differ_screen_WHO_region_discounted_DALY_cost_HPburden) <- c("UBT AFR","UBT AMR","UBT EMR","UBT EUR","UBT SEAR","UBT WPR","SAT AFR","SAT AMR","SAT EMR","SAT EUR","SAT SEAR","SAT WPR","UBT+SAT AFR","UBT+SAT AMR","UBT+SAT EMR","UBT+SAT EUR","UBT+SAT SEAR","UBT+SAT WPR","SAT+UBT AFR","SAT+UBT AMR","SAT+UBT EMR","SAT+UBT EUR","SAT+UBT SEAR","SAT+UBT WPR")

#Disease burden by WHO region
total_WHO_region_burden <- matrix(0,ncol = 77, nrow = 24, byrow = T)
colnames(total_WHO_region_burden) <- c("total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                       "20 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                       "20 age+40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                       "20、30、40、50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                       "40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                       "40 age+50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP"
)
rownames(total_WHO_region_burden) <- c("UBT AFR","UBT AMR","UBT EMR","UBT EUR","UBT SEAR","UBT WPR","SAT AFR","SAT AMR","SAT EMR","SAT EUR","SAT SEAR","SAT WPR","UBT+SAT AFR","UBT+SAT AMR","UBT+SAT EMR","UBT+SAT EUR","UBT+SAT SEAR","UBT+SAT WPR","SAT+UBT AFR","SAT+UBT AMR","SAT+UBT EMR","SAT+UBT EUR","SAT+UBT SEAR","SAT+UBT WPR")

# NNS by WHO region, all intervention strategies
total_WHO_NNS <- matrix(0, nrow = 24, ncol = 5, byrow = T)
colnames(total_WHO_NNS) <- c("GC cases","GCdeaths cases","PUD cases","PUDdeaths cases","DALYs")
rownames(total_WHO_NNS) <- c("UBT AFR","UBT AMR","UBT EMR","UBT EUR","UBT SEAR","UBT WPR","SAT AFR","SAT AMR","SAT EMR","SAT EUR","SAT SEAR","SAT WPR","UBT+SAT AFR","UBT+SAT AMR","UBT+SAT EMR","UBT+SAT EUR","UBT+SAT SEAR","UBT+SAT WPR","SAT+UBT AFR","SAT+UBT AMR","SAT+UBT EMR","SAT+UBT EUR","SAT+UBT SEAR","SAT+UBT WPR")

#The average cost per person and DALY averted per person under different intervention methods, according to World Bank income level
differ_screen_worldbank_region_discounted_DALY_cost_HPburden <- matrix(0, nrow = 16, ncol = 17, byrow = TRUE)
colnames(differ_screen_worldbank_region_discounted_DALY_cost_HPburden) <- c("discounted_cost_HP","discounted_DALY_HP","20 age","discounted_cost_HP","discounted_DALY_HP","20+40 age","discounted_cost_HP","discounted_DALY_HP","20、30、40、50 age","discounted_cost_HP","discounted_DALY_HP","40 age","discounted_cost_HP","discounted_DALY_HP","40+50 age","discounted_cost_HP","discounted_DALY_HP")
rownames(differ_screen_worldbank_region_discounted_DALY_cost_HPburden) <- c("UBT HIC","UBT UMIC","UBT LMIC","UBT LIC","SAT HIC","SAT UMIC","SAT LMIC","SAT LIC","UBT+SAT HIC","UBT+SAT UMIC","UBT+SAT LMIC","UBT+SAT LIC","SAT+UBT HIC","SAT+UBT UMIC","SAT+UBT LMIC","SAT+UBT LIC")


#Appendix 7.4 Health impact of H. pylori screening and eradication on DALYs in the 20-year-old cohort of 2024, by WHO region and World Bank income group
Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank <- matrix(0, nrow = 21, ncol = 10,byrow = TRUE)
rownames(Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank) <- differ_screen_rownames
colnames(Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank) <- c("AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")

#Appendix 7.7 Incremental cost-effectiveness ratios for H. pylori screening and eradication, by WHO region and World Bank income group
Appendix_7.7_ICER_WHO_and_world_bank <- matrix(0, nrow = 20, ncol = 10,byrow = TRUE)
rownames(Appendix_7.7_ICER_WHO_and_world_bank) <- differ_screen_rownames[-1]
colnames(Appendix_7.7_ICER_WHO_and_world_bank) <- c("AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")

# Appendix7.9 Country-specific results for lifetime H. pylori-attributable disease burden and economic evaluation of one-time screening and eradication at the ages of 40 and 50
Appendix_7.11_Country_specific_results <- matrix(0, ncol = 10, nrow = 185, byrow = T)
colnames(Appendix_7.11_Country_specific_results) <- c("country","GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY", "ICER","Comparison with GDP per capita","Comparison with threshold by Pichon-Riviere","Health opportunity cost threshold")

#The average cost per person and DALY averted per person under different intervention methods, according to World Bank income group
differ_screen_worldbank_region_discounted_DALY_cost_HPburden <- matrix(0, nrow = 16, ncol = 17, byrow = TRUE)
colnames(differ_screen_worldbank_region_discounted_DALY_cost_HPburden) <- c("discounted_cost_HP","discounted_DALY_HP","20 age","discounted_cost_HP","discounted_DALY_HP","20+40 age","discounted_cost_HP","discounted_DALY_HP","20、30、40、50 age","discounted_cost_HP","discounted_DALY_HP","40 age","discounted_cost_HP","discounted_DALY_HP","40+50 age","discounted_cost_HP","discounted_DALY_HP")
rownames(differ_screen_worldbank_region_discounted_DALY_cost_HPburden) <- c("UBT HIC","UBT UMIC","UBT LMIC","UBT LIC","SAT HIC","SAT UMIC","SAT LMIC","SAT LIC","UBT+SAT HIC","UBT+SAT UMIC","UBT+SAT LMIC","UBT+SAT LIC","SAT+UBT HIC","SAT+UBT UMIC","SAT+UBT LMIC","SAT+UBT LIC")

#Disease burden by World Bank income group
total_worldbank_region_burden <- matrix(0,ncol = 77, nrow = 16, byrow = T)
colnames(total_worldbank_region_burden) <- c("total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                             "20 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                             "20 age+40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                             "20、30、40、50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                             "40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                             "40 age+50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP"
)
rownames(total_worldbank_region_burden) <- c("UBT HIC","UBT UMIC","UBT LMIC","UBT LIC","SAT HIC","SAT UMIC","SAT LMIC","SAT LIC","UBT+SAT HIC","UBT+SAT UMIC","UBT+SAT LMIC","UBT+SAT LIC","SAT+UBT HIC","SAT+UBT UMIC","SAT+UBT LMIC","SAT+UBT LIC")

# NNS by World Bank income group, all intervention strategies
total_World_Bank_NNS <- matrix(0, nrow = 16, ncol = 5, byrow = T)
colnames(total_World_Bank_NNS) <- c("GC cases","GCdeaths cases","PUD cases","PUDdeaths cases","DALYs")
rownames(total_World_Bank_NNS) <- c("UBT HIC","UBT UMIC","UBT LMIC","UBT LIC","SAT HIC","SAT UMIC","SAT LMIC","SAT LIC","UBT+SAT HIC","UBT+SAT UMIC","UBT+SAT LMIC","UBT+SAT LIC","SAT+UBT HIC","SAT+UBT UMIC","SAT+UBT LMIC","SAT+UBT LIC")


#03 Input parameters ######  
#Configure intervention characteristics, treatment efficacy, costs, utilities, discount rate, and coverage

price_reduction <- 1 # Price adjustment factor (1 = no adjustment
discount_rate <- 0.03
#Linear equation for calculating costs of different countries
#Linear regression equation for screening the cost of UBT
UBT_cost <- c(((45+70)/2)*(1+(131.507202-110.6033122)/110.6033122)/0.92, 2070480/42000*1.25108823, 36.9*131.50*(1+(114.413781-107.8396906)/107.8396906)/151.37, 
              33*1165.36*(1+(132.1955634-115.1586343)/115.1586343)/1363.38, 30.36*(1+(118.7795844-101.6921254)/101.6921254)/0.92, 640/3.75*(1+(134.5964749-115.2257634)/115.2257634), 30.8*(1+(147.4107638-76.04031811)/76.04031811)/0.78, 
              38.7*3.34*(1+(132.7695384-97.83239896)/97.83239896)/4.58, 74.96*1.03*(1+(138.1081855-105.4522038)/105.4522038)/1.37, 20.87*6.76*(1+(132.5175819-119.0880504)/119.0880504)/7.20, 15*2.556878,
              140*0.97*(1+(144.3028096-103.3038502)/103.3038502)/1.52, 15.1*1.529161, 102.81*(1+(143.857336-108.5669321)/108.5669321), 83*1.59*(1+(133.1571962-88.79018012)/88.79018012)/1.34
)
GDP_per_capita_UBT <- c(35297.0095, 4771.40029, 32475.8925, 36238.64, 24752.10684, 35057.22523, 52636.78659,  11867.25864, 54282.61761 ,13303.14815, 
                        1484.749859, 64407.48426, 3338.473714, 85809.90038, 90674.06663) #The per capita GDP of the country corresponding to the UBT cost in 2024
X1 <- log(GDP_per_capita_UBT) ; X2 <- log(GDP_per_capita_UBT)^2
Y <- UBT_cost/GDP_per_capita_UBT
model_UBT_cost <- lm(Y~X1 + X2)

#Linear regression equation for screening the cost of SAT
SAT_cost <- c(
  409316/42000*1.25108823, 19.7*(1+(143.857336-108.5669321)/108.5669321), 80/7.08, 
  22*0.97*(1+(144.3028096-103.3038502)/103.3038502)/1.52,
  7.19*1.529161, 34*(1+(138.108185-95.6926159)/95.6926159)/1.37, 14.68*109.75*(1+(114.413781-105.211812)/105.211812)/151.37, 16.7*0.88*(1+(147.410764-120.806362)/120.806362)/0.92
)
GDP_per_capita_SAT <- c(4771.40029, 85809.90038, 13303.14815, 
                        64407.48426, 3338.473714, 54282.61761, 32475.8925, 52636.78659) #The per capita GDP of the country corresponding to the SAT cost in 2024

X3 <- log(GDP_per_capita_SAT) ; X4 <- log(GDP_per_capita_SAT)^2
Y <- SAT_cost/GDP_per_capita_SAT
model_SAT_cost <- lm(Y~X3 + X4)

#Linear regression equation for the cost of GC treatment
GC_cost <- c(40848.8149704906, 11614.3541751206, 3187.68819614105, 
             6282.94210796826, 4576.50531626066, 68040.448244922, 
             27633.467981239, 17011.2794582453, 503.60946956775, 
             16931.1304428251, 24619.266629322, 563.906004582903, 
             5124.42300378239, 31899.0173323947, 47926.1664515072, 
             43837.95432, 1711.364024, 647.0214719, 
             942.7829262, 3249.594148, 2354.396575, 
             35124.05528, 9014.384554)
GDP_per_capita_GC <- c(54282.6176051733, 10280.3148624429, 4771.40029026226, 
                       48747.0136853042, 19102.8521936399, 85809.9003846356, 
                       90674.066632628, 32475.8924992191, 416.85, 36238.64, 
                       52636.7865943853, 2696.66389984463, 35297.0094995565, 
                       28844.4979246799, 40226.0472416173, 68218.7261019406, 
                       2206.1349785176, 4717.29028732449, 2593.41607390407, 
                       1447.31004458428, 16709.8893972307, 13858.2039802008, 
                       13303.1481543868)  #The per capita GDP of the country corresponding to the GC treatment cost in 2024
X5 <- log(GDP_per_capita_GC)
Y <- log(GC_cost)
model_GC_cost <- lm(Y~X5)

#Linear regression equation for the cost of PUD treatment
PUD_cost <- c(1975.697751,174.095758,745.0781692,916.1500872,
              1104.590095,506.8148669,2811.442719,939.47958)
GDP_per_capita_PUD <- c(36238.64,2696.6639,11867.25864,46150.48769,
                        85809.90038,13303.14815,35297.0095,36238.64)  #The per capita GDP of the country corresponding to the PUD treatment cost in 2024
X6 <- log(GDP_per_capita_PUD)
Y <- log(PUD_cost)
model_PUD_cost <- lm(Y~X6)

#Select the screening method
for (s in 1:4) {
  if(s == 1){
    First_line_screen <- "UBT"
    Second_line_screen <- "UBT"
    Third_line_screen <- "UBT"
  }else if(s == 2){
    First_line_screen <- "SAT"
    Second_line_screen <- "SAT"
    Third_line_screen <- "SAT"
  }else if(s == 3){
    First_line_screen <- "UBT"
    Second_line_screen <- "SAT"
    Third_line_screen <- "SAT"
  }else if(s == 4){
    First_line_screen <- "SAT"
    Second_line_screen <- "UBT"
    Third_line_screen <- "UBT"
  }
  
  for (num_country in 2:186) {  #The cycle of the country
    # Population data
    population_10ages <- as.numeric(total_data[num_country,10])
    total_population_10ages <- as.numeric(total_data[[10]][2:186])
    population_20ages <- as.numeric(total_data[num_country,22])
    total_population_20ages <- as.numeric(total_data[[22]][2:186])
    
    child_infection_rate <- as.numeric(total_data[num_country,13])
    adult_infection_rate <- as.numeric(total_data[num_country,14])
    
    NCGC_CGC_ratio <- total_data1$`NCGC:CGC ratio`[num_country-1]  #Gastric cancer subtype parameters (non-cardia vs cardia)
    NCGC_RR <- total_data1$NCGC_RR[num_country-1]  # H. pylori RR for non-cardia GC
    CGC_RR <- total_data1$CGC_RR[num_country-1]    # H. pylori RR for cardia GC
    
    GDP_per_captia <- as.numeric(total_data[num_country,15])  # 2024 GDP per capita (US$)
    GC_5years_survival<- as.numeric(total_data[num_country,12])
    
    life_expectancy_10ages <- 75 # 10-year-old lives to the age of 84, including the year of 84
    life_expectancy_20ages <-65 # 20-year-old lives to the age of 84，including the year of 84
    
    
    country_name <- as.character(total_data[num_country,5])
    threshold_2019 <- as.numeric(total_data[num_country,18])  #thresholds based on growth in life expectancy and health expenditure per capita （in 2019 value）
    threshold2 <- as.numeric(total_data$`16`[num_country]) #health opportunity cost thresholds (in 2024 value)
    region <- as.character(total_data[num_country,2])
    income_level <- as.character(total_data[num_country,6])
    MPR <- as.numeric(total_data[num_country,20])     #median price rate
    
    # Inflation and exchange rate parameters (for cost adjustment to 2024 US$)
    Inflation_2015to2024 <- as.numeric(total_data[num_country,21])
    Inflation_2017to2024 <- as.numeric(total_data[num_country,25])
    Inflation_2019to2024 <- as.numeric(total_data[num_country,26])
    Inflation_2010to2024 <- as.numeric(total_data[num_country,558])
    exchange_rate_2010 <- as.numeric(total_data[num_country,557])  
    exchange_rate_2024 <- as.numeric(total_data[num_country,556])
    exchange_rate_2017 <- as.numeric(total_data[num_country,27])
    exchange_rate_2019 <- as.numeric(total_data[num_country,28])
    Clarithromycin_resistance <- as.numeric(total_data[num_country,19])
    
    workingtime_week <- as.numeric(total_data1$Weekly_working_hours[num_country-1])
    GC_inpatient_time_days <- as.numeric(total_data1$Average_hospital_stay_for_GC[num_country-1]) # GC average hospital stay (days)
    PUD_inpatient_time_days <- as.numeric(total_data1$Average_length_of_hospital_stay_for_PUD[num_country-1]) # PUD average hospital stay (days)
    Ratio_inpatient_counterfactual_DALYs <- as.numeric(total_data1$Ratio_of_total_inpatient_admissions_to_counterfactual_DALYs[num_country-1])
    
    SOC <- as.character(total_data[num_country,555]) 
    
    PUD_RR<- 4.05
    GC_era_RR<- 0.64  # RR of GC incidence after successful eradication
    GC_death_RR <- 0.78  # RR of GC CFR after successful eradication
    PUD_era_RR<- 0.326  # RR of PUD incidence after successful eradication
    PUD_recurred_withHP<- 0.163  # PUD recurrence rate in H. pylori-positive patients
    PUD_recurred_withoutHP<- 0.119  # PUD recurrence rate in H. pylori-negative patients
    disability_weight_GCdia <- 0.288
    disability_weight_GCmet <- 0.451
    disability_weight_PUD <- 0.114
    disability_weight_GCcured <- 0.049
    coverage_rate <-0.7
    treatment_uptake <- 0.7
    
    #Parameters related to the screening and eradication effects
    sensitivity_UBT <- 0.94
    specificity_UBT <- 0.90
    sensitivity_SAT <- 0.83
    specificity_SAT <- 0.90
    efficacy_First_line_BQT <- 0.837  #bismuth quadruple therapy
    efficacy_First_line_STT <- 0.799  #standard triple therapy
    efficacy_second_line_BQT <- 0.900  
    efficacy_second_line_LRT <- 0.745  #Levofloxacin triple therapy
    efficacy_third_line_HDDT <- 0.813  #High-dose PPI–amoxicillin dual therapy
    
    #Parameters for calculating costs
    #The cost of screening
    GDP_per_capita <- as.numeric(total_data[[15]][2:186])
    cost_UBT <- GDP_per_capita[num_country-1]*predict(model_UBT_cost, newdata = data.frame(X1 = c(log(GDP_per_capita[num_country-1])), X2 = c(log(GDP_per_capita[num_country-1])^2)))*price_reduction
    cost_SAT <- GDP_per_capita[num_country-1]*predict(model_SAT_cost, newdata = data.frame(X3 = c(log(GDP_per_capita[num_country-1])), X4 = c(log(GDP_per_capita[num_country-1])^2)))*price_reduction
    
    #The treatment costs for GC and PUD
    GC_QCI <- as.numeric(total_data1$GC_QCI[num_country-1])/100   #QCI quality-of-care-index of GC
    PUD_QCI <- as.numeric(total_data1$PUD_QCI[num_country-1])/100   #QCI quality-of-care-index of PUD
    cost_GC <- exp(predict(model_GC_cost, newdata = data.frame(X5 = c(log(GDP_per_capita[num_country-1])))))*GC_QCI
    cost_PUD <- exp(predict(model_PUD_cost, newdata = data.frame(X6 = c(log(GDP_per_capita[num_country-1])))))*PUD_QCI
    
    #The cost of eradication treatment
    global_Inflation_2015to2024 <- 0.349931277
    cost_BQT_2015 <- 4.14  ;cost_STT_2015 <- 6.44
    cost_LRT_2015 <- 3.48  ;cost_RTT_2015 <- 14.44  ;cost_HDDT_2015 <- 4.24
    cost_BQT <- cost_BQT_2015*MPR*(1+global_Inflation_2015to2024)*price_reduction
    cost_STT <- cost_STT_2015*MPR*(1+global_Inflation_2015to2024)*price_reduction
    cost_LRT <- cost_LRT_2015*MPR*(1+global_Inflation_2015to2024)*price_reduction
    cost_RTT <- cost_RTT_2015*MPR*(1+global_Inflation_2015to2024)*price_reduction
    cost_HDDT <- cost_HDDT_2015*MPR*(1+global_Inflation_2015to2024)*price_reduction
    
    cost_outpatient <- exchange_rate_2010*as.numeric(total_data[num_country,24])*(1+Inflation_2010to2024)/exchange_rate_2024*price_reduction  #The cost of outpatient consultation before eradication treatment
    
    #When the coverage rate exceeds 70%, all direct costs will increase by 50%
    if(coverage_rate > 0.7){
      adj_factor <- (0.7 + 1.5 * (coverage_rate - 0.7)) / coverage_rate   #Calculate the adjustment coefficient: within 70% of the original price, the excess part will be priced at 1.5 times
      
      cost_UBT <- cost_UBT*adj_factor ; cost_SAT <- cost_SAT*adj_factor
      cost_BQT <- cost_BQT*adj_factor
      cost_STT <- cost_STT*adj_factor ; cost_LRT <- cost_LRT*adj_factor
      cost_RTT <- cost_RTT*adj_factor ; cost_HDDT <- cost_HDDT*adj_factor
      cost_outpatient <- cost_outpatient*adj_factor
    }
    
    threshold1 <- exchange_rate_2019*threshold_2019*(1+Inflation_2019to2024)/exchange_rate_2024  ##thresholds based on growth in life expectancy and health expenditure per capita （in 2024 value）
    
    screen_time <- 1 #Screening time (hour)
    outpatient_time <- 1 #Time of outpatient consultation prior to eradication therapy (hour)
    person_accompany_inpatient <- 1.25 #Number of caregivers accompanied (person)
    person_accompany_home <- 1.25
    GC_recovery_home <- 20 #Inpatient recovery at home for GC patients (day)
    
    time_PUD <- 4/52 #Average PUD course (week) divided by 52 weeks of the year
    PUD_recovery_home <- 10 #Inpatient recovery at home for PUD patients (day)
    
    Ratio_inpatient_counterfactual_DALYs_USA <- 0.17 #the ratio of total hospitalized patients to counterfactual DALYs in USA
    rate_GChospital_USA <- 21540/71670.92  #annual hospitalization rates for GC in USA
    rate_PUDhospital_USA <- 323115377*50.8/100000 /450440.21  #annual hospitalization rates for PUD in USA
    rate_GChospital <- Ratio_inpatient_counterfactual_DALYs/Ratio_inpatient_counterfactual_DALYs_USA * rate_GChospital_USA
    rate_PUDhospital <- Ratio_inpatient_counterfactual_DALYs/Ratio_inpatient_counterfactual_DALYs_USA * rate_PUDhospital_USA
    
    #Parameter conversion and calculation
    discount_productive_life <- numeric(length = 45)   #The total years of productivity lost from the age of 65 to the age of 20
    discount_production <- numeric(length = 45)   #Years of productivity lost per year from age 65 to age 20
    for(i in 1:45){
      discount_production[i] <- 1/(1 + discount_rate)^(i- 0.5)
    }
    for(i in 1:45){
      discount_productive_life[i] <- sum(discount_production[i:45])
    }
    discount_productive_life[46] <- 0 
    
    discount_Years_Life_Lost <- numeric(length = 65) #The total number of life years lost from the age of 84 to the age of 20.
    discount_Years <- numeric(length = 65)  #The number of life years lost per year from the age of 84 to the age of 20.
    for(i in 1:65){
      discount_Years[i] <- 1 / (1 + discount_rate)^(i - 0.5)
    }
    for(i in 1:65){
      discount_Years_Life_Lost[i] <- sum(discount_Years[i:65])
    }
    discount_Years_Life_Lost[66] <- 0
    
    num_cycles1 <-life_expectancy_10ages
    
    #Calculation of all-cause mortality rate
    survivors_per10W<- as.numeric(total_data[num_country,29:129])
    total_survivor_rates<-numeric(length(survivors_per10W)-1)
    for(i in 2:length(survivors_per10W)){
      total_survivor_rates[i-1]<-survivors_per10W[i]/survivors_per10W[i-1]
    }
    mortality_rates<- 1-total_survivor_rates
    
    #subtracting GC- and PUD-specific mortality rates from age-specific all-cause mortality
    GC_mortality_per10W <- 1 - exp(-as.numeric(total_data[num_country,354:453])/100000)
    PUD_mortality_per10W <- 1- exp(-as.numeric(total_data[num_country,153:252])/100000)
    
    survivor_rates <- numeric(90)  #The survival rate after age 10 is extracted
    for(i in 1:90){
      survivor_rates[i] <- 1- mortality_rates[i+10] + GC_mortality_per10W[i+10] + PUD_mortality_per10W[i+10]
    }
    death_probs <- 1-survivor_rates
    
    
    #04 The annual infection rate calculation ######
    #Calibrates annual infection rates to match national prevalence data
    group_population_10ages <- as.numeric(total_data[num_country,131:151]) #Extract population data for age groups 10 years and older
    group_survivors_per10W <- numeric(21)
    group_correction_factors <- numeric(100)
    group_survivors_per10W[21] <- survivors_per10W[101]  # Assign survivors for the 100+ age group to the last element
    
    for(i in c(seq(5,100, by=5))){  #Calculate survivors per 100,000 for each 5-year age group
      group_survivors_per10W[i/5] <- sum(survivors_per10W[i],survivors_per10W[i-1],survivors_per10W[i-2],survivors_per10W[i-3],survivors_per10W[i-4])
    }
    for(i in 1:21){  # Calculate correction factors for each age group. Formula: (population proportion of age group) / (survivor proportion of age group)
      group_correction_factors[i] <- (group_population_10ages[i]/sum(group_population_10ages))/(group_survivors_per10W[i]/sum(group_survivors_per10W))
    }
    correction_factors <- rep(group_correction_factors,c(rep(5,length(group_correction_factors))))  # Expand correction factors from 21 age groups to 100 individual ages
    
    # Calculate annual infection rate using binary search method
    a_start <- 0  ; a_end <- 1 ; tolerance <- 1e-6   # Set initial search range and convergence tolerance
    a_mid <- (a_start + a_end) / 2
    iter <- 0
    # Iterative binary search to find the annual infection rate
    repeat {  
      iter <- iter + 1
      B <- 0 ; C <- 0  # B: total infected, C: total uninfected
      for (i in 0:(num_cycles1-1)) {  # Simulate population over multiple cycles
        alive <- population_10ages * prod(1 - mortality_rates[11:(i+11)])  
        infected <- alive * (1 - (1 - a_mid)^i)*(1-child_infection_rate)+ alive*child_infection_rate  
        uninfected <- alive - infected
        # Accumulate data for adults aged 20 and above
        if (i >= 10) {
          B <- B + infected * correction_factors[i + 21]
          C <- C + uninfected * correction_factors[i + 21]
        }
      }
      ratio <- B / (B + C)  # Calculate the proportion of infected individuals in the adult population
      if (abs(ratio - adult_infection_rate) < tolerance) break
      
      if (ratio < adult_infection_rate) {
        a_start <- a_mid
      } else {
        a_end <- a_mid
      }
      a_mid <- (a_start + a_end) / 2
      
      a_mid <- max(0, min(1, a_mid))  # Ensure the infection rate stays within valid range [0, 1]
    }
    infected_rate <- a_mid # Store the converged annual infection rate
    
    
    
    #05 Disease Parameters Stratified by HP Status ######
    # Calculates GC/PUD incidence and CG case fatality by H. pylori status
    
    # Define Markov model states and initial population distribution at age 10
    state1 <-c("Dead", "HP+", "HP-")
    initial_state1 <- c(0, child_infection_rate, 1-child_infection_rate)   
    transition_matrix <- matrix(c(  
      1, 0, 0,       
      0, 1, 0,     
      0, infected_rate, 1-infected_rate 
    ), nrow=3, byrow=TRUE, dimnames = list(state1,state1))  
    state_counts1 <- matrix(0, nrow=num_cycles1+1, ncol=3)  # Matrix to store state proportions across all simulation cycles
    colnames(state_counts1) <- c("Dead", "HP+", "HP-")  
    state_counts1[1,] <- initial_state1  
    
    for (cycle in 1:num_cycles1) {   
      transition_matrix[2,1] <- death_probs[cycle]   # Update transition probabilities with age-specific mortality rates
      transition_matrix[3,1] <- death_probs[cycle]  
      transition_matrix[2,2] <- 1-death_probs[cycle]
      transition_matrix[3,2]<-infected_rate*(1-death_probs[cycle])
      transition_matrix[3,3] <- 1-infected_rate*(1-death_probs[cycle])-death_probs[cycle]
      # Calculate state distribution for next cycle
      current_state <- state_counts1[cycle, ]    
      next_state <- current_state %*% transition_matrix  
      state_counts1[cycle+1, ] <- next_state
    }
    
    #Calculate HP prevalence at age 20
    prevalence_HP_20ages <- state_counts1[11,2]/sum(state_counts1[11,2],state_counts1[11,3])
    #Function to calculate cumulative HP prevalence over a range of cycles
    hp_ratio <- function(start, end) {  
      cum_hp_plus <- sum(state_counts1[start:end, "HP+"])  
      cum_hp_minus <- sum(state_counts1[start:end, "HP-"])  
      return(cum_hp_plus / (cum_hp_plus + cum_hp_minus))  
    } 
    cycle_groups <- c(seq(5,num_cycles1+1,by = 5))  # Group simulation cycles into 5-year age intervals
    
    # Calculate HP prevalence for each 5-year age group
    if((num_cycles1+1)%%5==0){
      hpgroup_rate<- numeric(length(cycle_groups))
      for(i in 1:length(cycle_groups)){
        hpgroup_rate[i]<-c(hp_ratio(cycle_groups[i]-4, cycle_groups[i])) 
      }
    }else{
      hpgroup_rate<- numeric(length(cycle_groups)+1)
      for(i in 1:length(cycle_groups)){
        hpgroup_rate[i]<-c(hp_ratio(cycle_groups[i]-4, cycle_groups[i])) 
      }
      hpgroup_rate[i+1]<- hp_ratio(cycle_groups[i]+1, num_cycles1+1)
    }
    
    survivor_rates_after20ages <- survivor_rates[11:90]  # Extract survival rates for individuals aged 20 and above
    
    # Calculate age-specific PUD case fatality rate (CFR)
    Total_PUD_CFR <- as.numeric(100)
    PUD_prevalence_num <- as.numeric(PUD_data_GBD[num_country,103:202])
    PUD_death_num <- as.numeric(PUD_data_GBD[num_country,3:102])
    Total_PUD_CFR <- PUD_death_num/PUD_prevalence_num
    PUD_CFR <- Total_PUD_CFR[21:100]  # Extract CFR for ages 20+
    for(i in 1:80){  # Cap CFR at 1 to ensure validity
      if(PUD_CFR[i] > 1){
        PUD_CFR[i] <-1
      }
    }
    
    # Extract overall age-specific incidence rates (convert from per 100,000 to per person)
    incidence_GC <- as.numeric(total_data[num_country,464:553])/100000
    incidence_PUD <- as.numeric(total_data[num_country,263:352])/100000
    
    hp_ratios <- rep(hpgroup_rate , c(rep(5,length(hpgroup_rate))))  # Expand 5-year HP prevalence estimates to annual values
    
    # Calculate gastric cancer (GC) incidence stratified by HP status
    Total_GC_incidence_rate_withHP <- numeric(length(incidence_GC))
    for(i in 1: (num_cycles1+1)){
      Total_GC_incidence_rate_withHP[i] <- NCGC_CGC_ratio/(NCGC_CGC_ratio+1)*incidence_GC[i]*NCGC_RR/(hp_ratios[i]*(NCGC_RR-1)+1) + 1/(NCGC_CGC_ratio+1)*incidence_GC[i]*CGC_RR/(hp_ratios[i]*(CGC_RR-1)+1)
    }
    Total_GC_incidence_withHP <- 1-exp(-Total_GC_incidence_rate_withHP)
    GC_incidence_withHP <- Total_GC_incidence_withHP[11:100]  # Extract for ages 20+
    
    Total_GC_incidence_rate_withoutHP <- numeric(length(incidence_GC))
    for(i in 1: (num_cycles1+1)){
      Total_GC_incidence_rate_withoutHP[i] <- NCGC_CGC_ratio/(NCGC_CGC_ratio+1)*incidence_GC[i]/(hp_ratios[i]*(NCGC_RR-1)+1) + 1/(NCGC_CGC_ratio+1)*incidence_GC[i]/(hp_ratios[i]*(CGC_RR-1)+1)
    }
    Total_GC_incidence_withoutHP <- 1-exp(-Total_GC_incidence_rate_withoutHP)
    GC_incidence_withoutHP <- Total_GC_incidence_withoutHP[11:100]  # Extract for ages 20+
    
    
    ## Calculate age-adjusted 5-year survival for gastric cancer
    GC_5years_net_survival <- numeric(length(incidence_GC))
    for(i in 1:(num_cycles1+1)){ # Adjustment factors based on published age-specific survival data
      if(i <= 20){ # Age <30
        GC_5years_net_survival[i] <- GC_5years_survival*(1-30/60)/(1-(3238+2582)/(5047+5045))
      }else if(i >20 & i<=30){
        GC_5years_net_survival[i] <- GC_5years_survival*(1-158/327)/(1-(3238+2582)/(5047+5045))
      }else if(i >30 & i<=40){
        GC_5years_net_survival[i] <- GC_5years_survival*(1-512/1015)/(1-(3238+2582)/(5047+5045))
      }else if(i >40 & i<=50){
        GC_5years_net_survival[i] <- GC_5years_survival*(1-1028/1944)/(1-(3238+2582)/(5047+5045))
      }else if(i >50 & i<=60){
        GC_5years_net_survival[i] <- GC_5years_survival*(1-1529/2710)/(1-(3238+2582)/(5047+5045))
      }else if(i >60 & i<=70){
        GC_5years_net_survival[i] <- GC_5years_survival*(1-1708/2784)/(1-(3238+2582)/(5047+5045))
      }else if(i >70){
        GC_5years_net_survival[i] <- GC_5years_survival*(1-855/1252)/(1-(3238+2582)/(5047+5045))
      }
    }
    
    # Calculate gastric cancer case fatality rate (CFR) stratified by HP status
    Total_GC_CFR_withHP <- numeric(length(incidence_GC))
    Total_GC_CFR_withoutHP <- numeric(length(incidence_GC))
    for(i in 1: (num_cycles1+1)){
      death_hazard_total <- -log(1 - (1 - exp(log(1 - (1 - GC_5years_net_survival[i])) / 5)))
      death_hazard_withHP <- death_hazard_total/(hp_ratios[i] + GC_death_RR * (1 - hp_ratios[i]))
      death_hazard_withoutHP <- death_hazard_total * GC_death_RR/(hp_ratios[i] + GC_death_RR * (1 - hp_ratios[i]))
      Total_GC_CFR_withHP[i] <- 1 - exp(-death_hazard_withHP)
      Total_GC_CFR_withoutHP[i] <-  1 - exp(-death_hazard_withoutHP)
    }
    GC_CFR_withHP <- Total_GC_CFR_withHP[11:100]  # Extract for ages 20+
    GC_CFR_withoutHP <- Total_GC_CFR_withoutHP[11:100]  # Extract for ages 20+
    
    
    
    # Calculate peptic ulcer disease (PUD) incidence stratified by HP status
    Total_PUD_incidence_rate_withHP <- numeric(length(incidence_PUD))
    for(i in 1: (num_cycles1+1)){
      Total_PUD_incidence_rate_withHP[i] <- incidence_PUD[i]*PUD_RR/(hp_ratios[i]*(PUD_RR-1)+1)
    }
    Total_PUD_incidence_withHP <- 1-exp(-Total_PUD_incidence_rate_withHP)
    PUD_incidence_withHP <- Total_PUD_incidence_withHP[11:100]  # Extract for ages 20+
    
    
    Total_PUD_incidence_rate_withoutHP <- numeric(length(incidence_PUD))
    for(i in 1: (num_cycles1+1)){
      Total_PUD_incidence_rate_withoutHP[i] <- incidence_PUD[i]/(hp_ratios[i]*(PUD_RR-1)+1)
    }
    Total_PUD_incidence_withoutHP <- 1-exp(-Total_PUD_incidence_rate_withoutHP)
    PUD_incidence_withoutHP <- Total_PUD_incidence_withoutHP[11:100]
    
    # Calculate disease incidence rates after successful HP eradication therapy
    GC_incidence_era <- 1-exp(-GC_era_RR*Total_GC_incidence_rate_withHP[11:100])
    
    PUD_incidence_era <- 1-exp(-PUD_era_RR*Total_PUD_incidence_rate_withHP[11:100])
    
    
    #06 No Intervention Markov Model (Starting at Age 20) #####
    # Simulates the natural history of GC and PUD without population based screening intervention (baseline scenario)
    num_cycles2 <- life_expectancy_20ages  # Number of annual cycles from age 20 to 84 age
    state2<- c("HP+","HP-","PUD+","PUD-","GC1_dia+","GC1_dia-","GC1_ter","GC2_dia+","GC2_dia-","GC2_ter","GC3_dia+","GC3_dia-","GC3_ter","GC4_dia+","GC4_dia-","GC4_ter","GC5_dia+","GC5_dia-","GC5_ter","GC_cured","death_other_cause","death_GC","death_PUD")
    utility_values<- c(0 ,0 ,time_PUD*disability_weight_PUD ,time_PUD*disability_weight_PUD ,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet ,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet ,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet ,
                       disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet,disability_weight_GCcured ,0 ,0 ,0 )  # Define health utility values for each state
    cost<- c(0 ,0 ,cost_PUD ,cost_PUD ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,0 ,0 ,0 ,0 )  # Define direct medical costs for each health state
    #Define societal costs: productivity loss from accompanying caregivers
    cost_society_accompany <- c(0, 0, rate_PUDhospital*(person_accompany_inpatient*PUD_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*PUD_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_PUDhospital*(person_accompany_inpatient*PUD_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*PUD_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365),
                                0, 0, 0, 0
    )
    # Define costs: productivity loss from patients themselves
    cost_society_patient <- c(0, 0, time_PUD*disability_weight_PUD*GDP_per_capita[num_country-1], time_PUD*disability_weight_PUD*GDP_per_capita[num_country-1], 
                              disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                              disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                              disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                              disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                              disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                              disability_weight_GCcured*GDP_per_capita[num_country-1], 0 ,0 , 0
    )
    
    initial_state2<- c(prevalence_HP_20ages, 1-prevalence_HP_20ages, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)  # Initialize population distribution at age 20 (no disease states)
    state_counts2 <- matrix(0, nrow=num_cycles2+1, ncol=23)  
    colnames(state_counts2) <- state2  
    state_counts2[1, ] <- initial_state2
    
    # Initialize transition matrix (23x23) with zeros
    transition_matrix_no_intervention<- matrix(c(rep(0,529) 
    ), nrow = 23, byrow = TRUE, dimnames = list(state2, state2))
    
    # Run Markov model simulation over all cycles
    for (i in 1:num_cycles2) {  
      # Update transition probabilities for HP+ state (no disease)
      transition_matrix_no_intervention[1,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*(1-PUD_incidence_withHP[i])
      transition_matrix_no_intervention[1,3] <- survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*PUD_incidence_withHP[i]
      transition_matrix_no_intervention[1,5] <- survivor_rates_after20ages[i]*GC_incidence_withHP[i]*(1-GC_CFR_withHP[i+1])
      transition_matrix_no_intervention[1,7] <- survivor_rates_after20ages[i]*GC_incidence_withHP[i]*GC_CFR_withHP[i+1]
      transition_matrix_no_intervention[1,21] <- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for HP- state (no disease)
      transition_matrix_no_intervention[2,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*infected_rate
      transition_matrix_no_intervention[2,2] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*(1-infected_rate)
      transition_matrix_no_intervention[2,3] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*infected_rate
      transition_matrix_no_intervention[2,4] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*(1-infected_rate)
      transition_matrix_no_intervention[2,5] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention[2,6] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention[2,7] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention[2,21] <- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for PUD+ state (HP+)
      transition_matrix_no_intervention[3,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*(1-PUD_recurred_withHP)
      transition_matrix_no_intervention[3,3] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*PUD_recurred_withHP
      transition_matrix_no_intervention[3,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withHP[i]*(1-GC_CFR_withHP[i+1])
      transition_matrix_no_intervention[3,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withHP[i]*GC_CFR_withHP[i+1]
      transition_matrix_no_intervention[3,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[3,23]<- survivor_rates_after20ages[i]*PUD_CFR[i]
      # Update transition probabilities for PUD- state (HP-)
      transition_matrix_no_intervention[4,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*infected_rate
      transition_matrix_no_intervention[4,2] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*(1-infected_rate)
      transition_matrix_no_intervention[4,3] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*infected_rate
      transition_matrix_no_intervention[4,4] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*(1-infected_rate)
      transition_matrix_no_intervention[4,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention[4,6] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention[4,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention[4,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[4,23]<- survivor_rates_after20ages[i]*PUD_CFR[i]
      # Update transition probabilities for diagnosed GC Stage 1 (HP+)
      transition_matrix_no_intervention[5,8]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
      transition_matrix_no_intervention[5,10]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
      transition_matrix_no_intervention[5,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 1 (HP-)
      transition_matrix_no_intervention[6,8]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention[6,9]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention[6,10]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention[6,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for Metastatic GC Stage 1
      transition_matrix_no_intervention[7,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[7,22]<- survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 2 (HP+)
      transition_matrix_no_intervention[8,11]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
      transition_matrix_no_intervention[8,13]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
      transition_matrix_no_intervention[8,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 2 (HP-)
      transition_matrix_no_intervention[9,11]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention[9,12]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention[9,13]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention[9,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for Metastatic GC Stage 2
      transition_matrix_no_intervention[10,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[10,22]<- survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 3 (HP+)
      transition_matrix_no_intervention[11,14]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
      transition_matrix_no_intervention[11,16]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
      transition_matrix_no_intervention[11,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 3 (HP-)
      transition_matrix_no_intervention[12,14]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention[12,15]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention[12,16]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention[12,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for Metastatic GC Stage 3
      transition_matrix_no_intervention[13,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[13,22]<- survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 4 (HP+)
      transition_matrix_no_intervention[14,17]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
      transition_matrix_no_intervention[14,19]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
      transition_matrix_no_intervention[14,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 4 (HP-)
      transition_matrix_no_intervention[15,17]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention[15,18]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention[15,19]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention[15,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for Metastatic GC Stage 4
      transition_matrix_no_intervention[16,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[16,22]<- survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 5 (HP+)
      transition_matrix_no_intervention[17,20]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention[17,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for diagnosed GC Stage 5 (HP-)
      transition_matrix_no_intervention[18,20]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention[18,21]<- 1-survivor_rates_after20ages[i]
      # Update transition probabilities for Metastatic GC Stage 5
      transition_matrix_no_intervention[19,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention[19,22]<- survivor_rates_after20ages[i]   
      # Update transition probabilities for GC Cured state
      transition_matrix_no_intervention[20,20]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention[20,21]<- 1-survivor_rates_after20ages[i]
      
      transition_matrix_no_intervention[21,21]<- 1  # Death from other causes
      transition_matrix_no_intervention[22,22]<- 1  # Death from gastric cancer
      transition_matrix_no_intervention[23,23]<- 1  # Death from peptic ulcer disease
      
      # Calculate state distribution for next cycle
      current_state2 <- state_counts2[i, ]  
      next_state <- current_state2 %*% transition_matrix_no_intervention  
      state_counts2[i+1, ] <- next_state 
    }
    
    #06.1 Disease Burden and Cost Calculation for No Intervention Cohort ####
    total_GC_cases2 <- population_20ages*sum(state_counts2[,5:7])  # Sum all GC states (diagnosed and terminal)
    total_GC_death2 <- population_20ages*state_counts2[num_cycles2+1,22]  # Cumulative GC deaths at end of simulation
    
    # Calculate annual peptic ulcer disease (PUD) incidence and recurrence
    PUD_incidence2<-numeric(length = num_cycles2)
    PUD_recur2 <- numeric(length = num_cycles2)
    for(i in 1:num_cycles2){
      # New PUD cases from HP+ and HP- healthy individuals
      PUD_incidence2[i] <- state_counts2[i,1]*survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*PUD_incidence_withHP[i] +
        state_counts2[i,2]*survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]
      # Recurrent PUD cases from previously infected individuals
      PUD_recur2[i] <- state_counts2[i,3]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*PUD_recurred_withHP +
        state_counts2[i,4]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP
    }
    # Calculate cumulative PUD outcomes
    total_PUD_incidence2<- population_20ages*sum(PUD_incidence2)  # Total new PUD cases
    total_PUD_recur2 <- population_20ages*sum(PUD_recur2)  # Total recurrent PUD cases
    total_PUD_death2 <- population_20ages*state_counts2[num_cycles2+1,23]  # Cumulative PUD deaths
    
    # Initialize vectors for utility and cost calculations
    correct_burden_DALY2 <- numeric(length = num_cycles2+1)
    correct_DALY2 <- numeric(length = num_cycles2+1)
    cost_treatment_disease_noInt_correct <- numeric(length = num_cycles2+1)
    cost_time_accompany_noInt_correct <- numeric(length = num_cycles2+1)
    cost_labor_disease_noInt_correct <- numeric(length = num_cycles2+1)
    productive_life_cost2_correct <- numeric(length = num_cycles2+1)
    
    
    # Calculate annual discounted DALYs and costs
    for(i in 2:(num_cycles2+1)){
      avg_state <- 0.5 * (state_counts2[i,] + state_counts2[i-1,])
      mid_discount_factor <- 1 / (1 + discount_rate)^(i - 1.5)
      remaining_years <- max(0, num_cycles2 - (i - 1.5))
      
      # Calculate undiscounted disease burden (DALYs)
      correct_burden_DALY2[i] <- sum(avg_state * utility_values) +  
        (sum(state_counts2[i, 22], state_counts2[i, 23]) - sum(state_counts2[i-1, 22], state_counts2[i-1, 23])) * remaining_years
      
      # Calculate discounted disease burden (DALYs)
      correct_YLD2 <- sum(avg_state * utility_values) * mid_discount_factor
      yll_discount2 <- 0.5 * (discount_Years_Life_Lost[i] + discount_Years_Life_Lost[i - 1])
      correct_YLL2 <- (sum(state_counts2[i, 22], state_counts2[i, 23]) - sum(state_counts2[i-1, 22], state_counts2[i-1, 23])) * yll_discount2
      correct_DALY2[i] <- correct_YLD2 + correct_YLL2
      
      cost_treatment_disease_noInt_correct[i] <- sum(avg_state * cost) * mid_discount_factor
      cost_time_accompany_noInt_correct[i] <- sum(avg_state * cost_society_accompany) * mid_discount_factor
      
      if((i-1.5) < 45){
        cost_labor_disease_noInt_correct[i] <- sum(avg_state * cost_society_patient * mid_discount_factor) # Indirect costs: patient productivity loss
      }else{
        cost_labor_disease_noInt_correct[i] <- 0
      }
      
      if((i-1.5) < 45){
        productive_life_cost2_correct[i] <- ((state_counts2[i,22]+state_counts2[i,23])-(state_counts2[i-1,22]+state_counts2[i-1,23]))*0.5*(discount_productive_life[i]+discount_productive_life[i-1])*GDP_per_capita[num_country-1]
      }else{
        productive_life_cost2_correct[i] <- 0
      }
    }
    
    # Calculate total disease burden
    total_burden_DALY <- population_20ages*sum(correct_burden_DALY2)  # Undiscounted total DALYs
    total_DALY2 <- population_20ages*sum(correct_DALY2)  # Discounted total DALYs
    
    total_direct_cost_noInt <- population_20ages*sum(cost_treatment_disease_noInt_correct)
    total_indirect_cost_noInt <- population_20ages*sum(cost_time_accompany_noInt_correct,cost_labor_disease_noInt_correct,productive_life_cost2_correct)
    total_cost2<- sum(total_direct_cost_noInt, total_indirect_cost_noInt)
    
    
    
    #07 Disease Burden and Cost Calculation Under Hypothetical No HP Infection Scenario #####
    # counterfactual model premised on the removal of all excess disease risks attributable to H. pylori infection, representing the non-H. pylori-attributable burden of GC and PUD
    
    state_withoutHP<- c("HP+","HP-","PUD+","PUD-","GC1_dia+","GC1_dia-","GC1_ter","GC2_dia+","GC2_dia-","GC2_ter","GC3_dia+","GC3_dia-","GC3_ter","GC4_dia+","GC4_dia-","GC4_ter","GC5_dia+","GC5_dia-","GC5_ter","GC_cured","death_other_cause","death_GC","death_PUD")
    utility_values<- c(0 ,0 ,time_PUD*disability_weight_PUD ,time_PUD*disability_weight_PUD ,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet ,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet ,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet ,
                       disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet,disability_weight_GCdia ,disability_weight_GCdia, disability_weight_GCmet,disability_weight_GCcured ,0 ,0 ,0 )
    initial_state_withoutHP <- c(prevalence_HP_20ages, 1-prevalence_HP_20ages, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
    state_counts_withoutHP <- matrix(0, nrow=num_cycles2+1, ncol=23)  
    colnames(state_counts_withoutHP) <- state_withoutHP  
    state_counts_withoutHP[1, ] <- initial_state_withoutHP
    
    transition_matrix_no_intervention_withoutHP<- matrix(c(rep(0,529) 
    ), nrow = 23, byrow = TRUE, dimnames = list(state_withoutHP, state_withoutHP))
    # Run Markov model simulation with no HP infection risk (using HP- incidence rates for counterfactual)
    for (i in 1:num_cycles2) {  
      transition_matrix_no_intervention_withoutHP[1,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])
      transition_matrix_no_intervention_withoutHP[1,3] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]
      transition_matrix_no_intervention_withoutHP[1,5] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])
      transition_matrix_no_intervention_withoutHP[1,7] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[1,21] <- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[2,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*infected_rate
      transition_matrix_no_intervention_withoutHP[2,2] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[2,3] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*infected_rate
      transition_matrix_no_intervention_withoutHP[2,4] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[2,5] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention_withoutHP[2,6] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[2,7] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[2,21] <- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[3,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)
      transition_matrix_no_intervention_withoutHP[3,3] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP
      transition_matrix_no_intervention_withoutHP[3,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])
      transition_matrix_no_intervention_withoutHP[3,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[3,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[3,23]<- survivor_rates_after20ages[i]*PUD_CFR[i]
      transition_matrix_no_intervention_withoutHP[4,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*infected_rate
      transition_matrix_no_intervention_withoutHP[4,2] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[4,3] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*infected_rate
      transition_matrix_no_intervention_withoutHP[4,4] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[4,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention_withoutHP[4,6] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[4,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[4,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[4,23]<- survivor_rates_after20ages[i]*PUD_CFR[i]
      transition_matrix_no_intervention_withoutHP[5,8]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])
      transition_matrix_no_intervention_withoutHP[5,10]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[5,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[6,8]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention_withoutHP[6,9]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[6,10]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[6,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[7,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[7,22]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[8,11]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])
      transition_matrix_no_intervention_withoutHP[8,13]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[8,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[9,11]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention_withoutHP[9,12]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[9,13]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[9,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[10,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[10,22]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[11,14]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])
      transition_matrix_no_intervention_withoutHP[11,16]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[11,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[12,14]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention_withoutHP[12,15]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[12,16]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[12,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[13,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[13,22]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[14,17]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])
      transition_matrix_no_intervention_withoutHP[14,19]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[14,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[15,17]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
      transition_matrix_no_intervention_withoutHP[15,18]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
      transition_matrix_no_intervention_withoutHP[15,19]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
      transition_matrix_no_intervention_withoutHP[15,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[16,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[16,22]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[17,20]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[17,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[18,20]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[18,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[19,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[19,22]<- survivor_rates_after20ages[i]   
      transition_matrix_no_intervention_withoutHP[20,20]<- survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[20,21]<- 1-survivor_rates_after20ages[i]
      transition_matrix_no_intervention_withoutHP[21,21]<- 1
      transition_matrix_no_intervention_withoutHP[22,22]<- 1
      transition_matrix_no_intervention_withoutHP[23,23]<- 1
      
      current_state_withoutHP <- state_counts_withoutHP[i, ]  
      next_state <- current_state_withoutHP %*% transition_matrix_no_intervention_withoutHP  
      state_counts_withoutHP[i+1, ] <- next_state 
    }
    # Calculate cumulative GC outcomes under no HP scenario
    total_GC_cases_withoutHP <- population_20ages*sum(state_counts_withoutHP[,5:7])
    total_GC_death_withoutHP <- population_20ages*state_counts_withoutHP[num_cycles2+1,22]
    
    # Calculate annual PUD incidence and recurrence under no HP scenario
    PUD_incidence2_withoutHP <-numeric(length = num_cycles2)
    PUD_recur_withoutHP <- numeric(length = num_cycles2)
    for(i in 1:num_cycles2){
      # New PUD cases from healthy individuals
      PUD_incidence2_withoutHP[i] <- state_counts_withoutHP[i,1]*survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i] +
        state_counts_withoutHP[i,2]*survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]
      # Recurrent PUD cases
      PUD_recur_withoutHP[i] <- state_counts_withoutHP[i,3]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP +
        state_counts_withoutHP[i,4]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP
    }
    # Calculate cumulative PUD outcomes under no HP scenario
    Total_PUD_incidence_rate_withoutHP<- population_20ages*sum(PUD_incidence2_withoutHP)
    total_PUD_recur_withoutHP <- population_20ages*sum(PUD_recur_withoutHP) 
    total_PUD_death_withoutHP <- population_20ages*state_counts_withoutHP[num_cycles2+1,23]
    
    
    # Initialize vectors for utility and cost calculations
    correct_burden_DALY_withoutHP <- numeric(length = num_cycles2+1)
    correct_DALY_withoutHP <- numeric(length = num_cycles2+1)
    cost_treatment_disease_correct_withoutHP <- numeric(length = num_cycles2+1)
    cost_time_accompany_correct_withoutHP <- numeric(length = num_cycles2+1)
    cost_labor_disease_correct_withoutHP <- numeric(length = num_cycles2+1)
    productive_life_cost2_correct_withoutHP <- numeric(length = num_cycles2+1)
    
    # Calculate annual discounted DALYs and costs
    for(i in 2:(num_cycles2+1)){
      avg_state <- 0.5 * (state_counts_withoutHP[i,] + state_counts_withoutHP[i-1,])
      mid_discount_factor <- 1 / (1 + discount_rate)^(i - 1.5)
      remaining_years <- max(0, num_cycles2 - (i - 1.5))
      
      # Calculate undiscounted disease burden (DALYs)
      correct_burden_DALY_withoutHP[i] <- sum(avg_state * utility_values) +  
        (sum(state_counts_withoutHP[i, 22], state_counts_withoutHP[i, 23]) - sum(state_counts_withoutHP[i-1, 22], state_counts_withoutHP[i-1, 23])) * remaining_years
      
      # Calculate discounted disease burden (DALYs)
      correct_YLD_withoutHP <- sum(avg_state * utility_values) * mid_discount_factor
      yll_discount_withoutHP <- 0.5 * (discount_Years_Life_Lost[i] + discount_Years_Life_Lost[i - 1])
      correct_YLL_withoutHP <- (sum(state_counts_withoutHP[i, 22], state_counts_withoutHP[i, 23]) - sum(state_counts_withoutHP[i-1, 22], state_counts_withoutHP[i-1, 23])) * yll_discount_withoutHP
      correct_DALY_withoutHP[i] <- correct_YLD_withoutHP + correct_YLL_withoutHP
      
      cost_treatment_disease_correct_withoutHP[i] <- sum(avg_state * cost) * mid_discount_factor
      cost_time_accompany_correct_withoutHP[i] <- sum(avg_state * cost_society_accompany) * mid_discount_factor
      
      if((i-1.5) < 45){
        cost_labor_disease_correct_withoutHP[i] <- sum(avg_state * cost_society_patient * mid_discount_factor) # Indirect costs: patient productivity loss
      }else{
        cost_labor_disease_correct_withoutHP[i] <- 0
      }
      
      if((i-1.5) < 45){
        productive_life_cost2_correct_withoutHP[i] <- ((state_counts_withoutHP[i,22]+state_counts_withoutHP[i,23])-(state_counts_withoutHP[i-1,22]+state_counts_withoutHP[i-1,23]))*0.5*(discount_productive_life[i]+discount_productive_life[i-1])*GDP_per_capita[num_country-1]
      }else{
        productive_life_cost2_correct_withoutHP[i] <- 0
      }
    }
    
    # Calculate total disease burden
    total_burden_DALY_withoutHP <- population_20ages*sum(correct_burden_DALY_withoutHP)  # Undiscounted total DALYs
    total_DALY_withoutHP <- population_20ages*sum(correct_DALY_withoutHP)  # Discounted total DALYs
    
    total_direct_cost_withoutHP <- population_20ages*sum(cost_treatment_disease_correct_withoutHP)
    total_indirect_cost_withoutHP <- population_20ages*sum(cost_time_accompany_correct_withoutHP,cost_labor_disease_correct_withoutHP,productive_life_cost2_correct_withoutHP)
    total_cost_withoutHP <- sum(total_direct_cost_withoutHP, total_indirect_cost_withoutHP)
    
    
    
    #07.1 HP-Attributable Disease Burden and Cost Calculation ####
    # Difference between base scenario (with HP) and counterfactual scenario (no HP)
    
    # HP-attributable disease outcomes
    burden_GC_HP_nointervation <- total_GC_cases2 - total_GC_cases_withoutHP
    burden_GCdeath_HP_nointervation <- total_GC_death2 - total_GC_death_withoutHP
    burden_PUD_HP_nointervation <- (total_PUD_incidence2 + total_PUD_recur2) - (Total_PUD_incidence_rate_withoutHP + total_PUD_recur_withoutHP)
    burden_PUD_recur_HP_nointervation <- 0
    burden_PUDdeath_HP_nointervation <- total_PUD_death2 - total_PUD_death_withoutHP
    # HP-attributable DALY burden
    burden_HP_DALY_nointervation_undiscounted <- total_burden_DALY - total_burden_DALY_withoutHP
    burden_HP_DALY_nointervation_discounted <- total_DALY2 - total_DALY_withoutHP
    
    # HP-attributable total costs
    total_direct_cost_noInt_dueto_HP <- total_direct_cost_noInt - total_direct_cost_withoutHP
    total_indirect_cost_noInt_dueto_HP <- total_indirect_cost_noInt - total_indirect_cost_withoutHP
    
    
    #08 Intervention Markov Model #####
    # Runs the screening and eradication model for intervention strategies
    
    # Define expanded health states including post-eradication states
    state3<- c("HP+","HP-","HPera","PUDera","PUD+","PUD-","GC1_dia+","GC1_dia-","GC1_ter","GC2_dia+",
               "GC2_dia-","GC2_ter","GC3_dia+","GC3_dia-","GC3_ter","GC4_dia+","GC4_dia-","GC4_ter","GC5_dia+","GC5_dia-","GC5_ter",
               "GC_cured","death_other_cause","death_GC","death_PUD")
    
    # Health utility values for intervention model states
    utility_values_era<- c(0 ,0 ,0 ,time_PUD*disability_weight_PUD ,time_PUD*disability_weight_PUD ,time_PUD*disability_weight_PUD ,disability_weight_GCdia ,disability_weight_GCdia ,disability_weight_GCmet ,disability_weight_GCdia ,
                           disability_weight_GCdia ,disability_weight_GCmet ,disability_weight_GCdia ,disability_weight_GCdia ,disability_weight_GCmet ,
                           disability_weight_GCdia ,disability_weight_GCdia ,disability_weight_GCmet ,disability_weight_GCdia ,disability_weight_GCdia ,disability_weight_GCmet ,disability_weight_GCcured ,0 ,0 ,0 )
    # Direct medical costs for intervention model states
    cost_era<- c(0 ,0 ,0 ,cost_PUD ,cost_PUD ,cost_PUD ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,cost_GC ,0 ,0 ,0 ,0 )
    
    
    
    # Initialize intervention volume tracking vectors
    eradication_number <- numeric(length = num_cycles2)
    screening_number <- numeric(length = num_cycles2)
    
    # Set diagnostic test parameters based on selected screening methods
    if(First_line_screen == "UBT"){
      First_line_screen_sensitivity <- sensitivity_UBT  ;First_line_screen_specificity <- specificity_UBT  ;First_line_screen_cost <- cost_UBT
    }else{
      First_line_screen_sensitivity <- sensitivity_SAT  ;First_line_screen_specificity <- specificity_SAT  ;First_line_screen_cost <- cost_SAT
    }
    if(Second_line_screen == "UBT"){
      Second_line_screen_sensitivity <- sensitivity_UBT  ;Second_line_screen_specificity <- specificity_UBT ;Second_line_screen_cost <- cost_UBT
    }else{
      Second_line_screen_sensitivity <- sensitivity_SAT  ;Second_line_screen_specificity <- specificity_SAT ;Second_line_screen_cost <- cost_SAT
    }
    if(Third_line_screen == "UBT"){
      Third_line_screen_sensitivity <- sensitivity_UBT  ;Third_line_screen_specificity <- specificity_UBT  ;Third_line_screen_cost <- cost_UBT
    }else if(Third_line_screen == "SAT"){
      Third_line_screen_sensitivity <- sensitivity_SAT  ;Third_line_screen_specificity <- specificity_SAT  ;Third_line_screen_cost <- cost_SAT
    }else{
      Third_line_screen_sensitivity <- 0  ;Third_line_screen_specificity <- 0  ;Third_line_screen_cost <- 0
    }
    
    #Set treatment parameters based on local clarithromycin resistance rate
    if(Clarithromycin_resistance > 0.15){
      First_line_treatment_efficacy <- efficacy_First_line_BQT    ;First_line_treatment_cost <- cost_BQT
      Second_line_treatment_efficacy <- efficacy_second_line_LRT  ;Second_line_treatment_cost <-  cost_LRT
      Third_line_treatment_efficacy <- efficacy_third_line_HDDT   ;Third_line_treatment_cost <- cost_HDDT
    }else{
      First_line_treatment_efficacy <- efficacy_First_line_STT    ;First_line_treatment_cost <- cost_STT
      Second_line_treatment_efficacy <- efficacy_second_line_BQT  ;Second_line_treatment_cost <- cost_BQT
      Third_line_treatment_efficacy <- efficacy_third_line_HDDT   ;Third_line_treatment_cost <- cost_HDDT
    }
    
    # Main intervention model function with initial screening age and interval
    model_intervention_multiple <- function(screen_age, screen_interval){
      
      # Initialize intervention cost tracking vectors
      cost_intervention<- numeric(length = num_cycles2)
      cost_intervention_time <- numeric(length = num_cycles2)
      # Societal costs: caregiver productivity loss
      cost_society_accompany1 <- c(0, 0, 0, rate_PUDhospital*(person_accompany_inpatient*PUD_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*PUD_recovery_home*GDP_per_capita[num_country-1]/365),
                                   rate_PUDhospital*(person_accompany_inpatient*PUD_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*PUD_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_PUDhospital*(person_accompany_inpatient*PUD_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*PUD_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   rate_GChospital*(person_accompany_inpatient*GC_inpatient_time_days*GDP_per_capita[num_country-1]/365 + person_accompany_home*GC_recovery_home*GDP_per_capita[num_country-1]/365), 
                                   0, 0, 0, 0
      )
      # Societal costs: patient productivity loss
      cost_society_patient1 <- c(0, 0, 0, time_PUD*disability_weight_PUD*GDP_per_capita[num_country-1], time_PUD*disability_weight_PUD*GDP_per_capita[num_country-1], time_PUD*disability_weight_PUD*GDP_per_capita[num_country-1], 
                                 disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                                 disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                                 disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                                 disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                                 disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCdia*GDP_per_capita[num_country-1], disability_weight_GCmet*GDP_per_capita[num_country-1],
                                 disability_weight_GCcured*GDP_per_capita[num_country-1], 0 ,0 , 0
      )
      
      # Convert screening age to model cycle index (age 20 = cycle 1)
      index_age <- screen_age - 19
      initial_state <- numeric(length = 25)
      state3<- c("HP+","HP-","HPera","PUDera","PUD+","PUD-","GC1_dia+","GC1_dia-","GC1_ter","GC2_dia+","GC2_dia-","GC2_ter","GC3_dia+","GC3_dia-",
                 "GC3_ter","GC4_dia+","GC4_dia-","GC4_ter","GC5_dia+","GC5_dia-","GC5_ter","GC_cured","death_other_cause","death_GC","death_PUD")
      
      # Initialize population state at first screening age
      # Calculate number of people successfully eradicated through 3-line treatment
      initial_state[3]<- coverage_rate*treatment_uptake*(state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy +  #一线筛查和根除
                                                           state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy  +  #二线筛查和根除
                                                           state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity*Third_line_treatment_efficacy)  #三线筛查和根除
      
      initial_state[1]<- state_counts2[index_age,1]-initial_state[3]  # Remaining HP+
      initial_state[2]<- state_counts2[index_age,2]  # HP- unchanged
      initial_state[4]<- 0   # No PUDera initially
      initial_state[5:25]<- state_counts2[index_age,3:23]  # Disease states unchanged
      
      # Initialize state counts matrix with pre-intervention data
      state_counts <- matrix(0, nrow=num_cycles2+1, ncol=25)
      colnames(state_counts)<-c(state3)
      state_counts[1:(index_age-1),1:2]<- state_counts2[1:(index_age-1),1:2]
      state_counts[1:(index_age-1),5:25]<-state_counts2[1:(index_age-1),3:23]
      state_counts[index_age, ]<-initial_state
      
      # Calculate first intervention costs (discounted)
      cost_intervention[1] <-
        # First line screening and treatment
        (First_line_screen_cost/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]+state_counts2[index_age,2])*coverage_rate + 
        (First_line_treatment_cost/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity + state_counts2[index_age,2]*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake + 
        # Second line screening and treatment
        ((Second_line_screen_cost/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity + state_counts2[index_age,2]*(1-First_line_screen_specificity)) +
           (Second_line_treatment_cost/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + (state_counts2[index_age,2]*(1-First_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity))  
        )*coverage_rate*treatment_uptake + 
        # Third line screening and treatment
        ((Third_line_screen_cost/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + (state_counts2[index_age,2]*(1-First_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity)) +
           (Third_line_treatment_cost/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity +
                                                                          state_counts2[index_age,2]*(1-First_line_screen_specificity)*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy*(1-Third_line_screen_specificity))
        )*coverage_rate*treatment_uptake + 
        # Outpatient visit costs
        (cost_outpatient/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity + state_counts2[index_age,2]*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake + 
        (cost_outpatient/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + (state_counts2[index_age,2]*(1-First_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity))*coverage_rate*treatment_uptake + 
        (cost_outpatient/(1+discount_rate)^(index_age-1))*(state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity +
                                                             state_counts2[index_age,2]*(1-First_line_screen_specificity)*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy*(1-Third_line_screen_specificity))*coverage_rate*treatment_uptake
      
      
      # Track intervention volumes
      eradication_number[1] <- (state_counts2[index_age,1]*First_line_screen_sensitivity + state_counts2[index_age,2]*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake #一线根除的人数
      screening_number[1] <- (state_counts2[index_age,1] + state_counts2[index_age,2])*coverage_rate 
      
      ## Calculate productivity loss from intervention time
      cost_intervention_time[1] <- (
        # Screening time for all three lines
        (GDP_per_capita[num_country-1]/(52*workingtime_week)*screen_time/(1+discount_rate)^(index_age-1))*((state_counts2[index_age,1]+state_counts2[index_age,2])*coverage_rate + 
                                                                                                             (state_counts2[index_age,1]*First_line_screen_sensitivity + state_counts2[index_age,2]*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake +
                                                                                                             (state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + (state_counts2[index_age,2]*(1-First_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity))*coverage_rate*treatment_uptake
        ) +
          # Outpatient visit time for all three lines
          (coverage_rate*treatment_uptake*GDP_per_capita[num_country-1]/(52*workingtime_week)*outpatient_time/(1+discount_rate)^(index_age-1))*((state_counts2[index_age,1]*First_line_screen_sensitivity + state_counts2[index_age,2]*(1-First_line_screen_specificity)) + 
                                                                                                                                                  (state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + (state_counts2[index_age,2]*(1-First_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity)) +
                                                                                                                                                  (state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity +
                                                                                                                                                     state_counts2[index_age,2]*(1-First_line_screen_specificity)*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts2[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy*(1-Third_line_screen_specificity))
          )
      )
      
      # Set initial HP recurrence rate based on pre-screening prevalence
      pre_screen_HPrate <- sum(state_counts[index_age,1], state_counts[index_age,5], state_counts[index_age,7], state_counts[index_age,10], state_counts[index_age,13], state_counts[index_age,16], state_counts[index_age,19])/
        (sum(state_counts[index_age,1:20]) - sum(state_counts[index_age,9] ,state_counts[index_age,12] ,state_counts[index_age,15] ,state_counts[index_age,18] ))
      if(pre_screen_HPrate >= 0.7){
        HP_recurred <- 0.109
      }else if(pre_screen_HPrate >= 0.5 && pre_screen_HPrate < 0.7 ){
        HP_recurred <- 0.037
      }else if(pre_screen_HPrate >= 0.3 && pre_screen_HPrate < 0.5){
        HP_recurred <- 0.034
      }else{
        HP_recurred <- 0.016
      }
      
      ## Initialize 25x25 transition matrix for intervention model
      transition_matrix_era<- matrix(c(
        rep(0,625)
      ), nrow = 25, byrow = TRUE, dimnames = list(state3, state3))
      
      for (m in 1:round(30/screen_interval+1)) { # m = screening round number
        if((index_age)<=(31-screen_interval)){ # Continue screening up to age 50
          for (i in index_age:(index_age+screen_interval-1)) {  
            # Update transition probabilities for HP+ state
            transition_matrix_era[1,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*(1-PUD_incidence_withHP[i])  
            transition_matrix_era[1,5] <- survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*PUD_incidence_withHP[i]
            transition_matrix_era[1,7] <- survivor_rates_after20ages[i]*GC_incidence_withHP[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[1,9] <- survivor_rates_after20ages[i]*GC_incidence_withHP[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[1,23] <- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for HP- state
            transition_matrix_era[2,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*infected_rate
            transition_matrix_era[2,2] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*(1-infected_rate)
            transition_matrix_era[2,5] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*infected_rate
            transition_matrix_era[2,6] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*(1-infected_rate)
            transition_matrix_era[2,7] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[2,8] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[2,9] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[2,23] <- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for HPera (post-eradication) state
            transition_matrix_era[3,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*(1-PUD_incidence_era[i])*HP_recurred
            transition_matrix_era[3,3] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*(1-PUD_incidence_era[i])*(1-HP_recurred)
            transition_matrix_era[3,5] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*PUD_incidence_era[i]*HP_recurred
            transition_matrix_era[3,4] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*PUD_incidence_era[i]*(1-HP_recurred)
            transition_matrix_era[3,7] <- survivor_rates_after20ages[i]*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*HP_recurred
            transition_matrix_era[3,8] <- survivor_rates_after20ages[i]*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*(1-HP_recurred)
            transition_matrix_era[3,9] <- survivor_rates_after20ages[i]*GC_incidence_era[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[3,23] <- 1-survivor_rates_after20ages[i] 
            # Update transition probabilities for PUDera (post-eradication PUD) state
            transition_matrix_era[4,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*(1-PUD_recurred_withoutHP)*HP_recurred
            transition_matrix_era[4,3] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*(1-PUD_recurred_withoutHP)*(1-HP_recurred)
            transition_matrix_era[4,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*PUD_recurred_withoutHP*HP_recurred
            transition_matrix_era[4,4] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*PUD_recurred_withoutHP*(1-HP_recurred)
            transition_matrix_era[4,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*HP_recurred
            transition_matrix_era[4,8] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*(1-HP_recurred)
            transition_matrix_era[4,9] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_era[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[4,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[4,25]<- survivor_rates_after20ages[i]*PUD_CFR[i]
            # Update transition probabilities for PUD+ (HP+) state
            transition_matrix_era[5,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*(1-PUD_recurred_withHP)
            transition_matrix_era[5,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*PUD_recurred_withHP
            transition_matrix_era[5,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withHP[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[5,9] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withHP[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[5,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[5,25]<- survivor_rates_after20ages[i]*PUD_CFR[i]
            # Update transition probabilities for PUD- (HP-) state
            transition_matrix_era[6,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*infected_rate
            transition_matrix_era[6,2] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*(1-infected_rate)
            transition_matrix_era[6,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*infected_rate
            transition_matrix_era[6,6] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*(1-infected_rate)
            transition_matrix_era[6,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[6,8] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[6,9] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[6,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[6,25]<- survivor_rates_after20ages[i]*PUD_CFR[i]
            # Update transition probabilities for diagnosed GC Stage 1 (HP+)
            transition_matrix_era[7,10]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[7,12]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[7,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 1 (HP-)
            transition_matrix_era[8,10]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[8,11]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[8,12]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[8,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for Metastatic GC Stage 1
            transition_matrix_era[9,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[9,24]<- survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 2 (HP+)
            transition_matrix_era[10,13]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[10,15]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[10,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 2 (HP-)
            transition_matrix_era[11,13]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[11,14]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[11,15]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[11,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for Metastatic GC Stage 2
            transition_matrix_era[12,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[12,24]<- survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 3 (HP+)
            transition_matrix_era[13,16]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[13,18]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[13,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 3 (HP-)
            transition_matrix_era[14,16]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[14,17]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[14,18]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[14,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for Metastatic GC Stage 3
            transition_matrix_era[15,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[15,24]<- survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 4 (HP+)
            transition_matrix_era[16,19]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[16,21]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[16,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 4 (HP-)
            transition_matrix_era[17,19]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[17,20]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[17,21]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[17,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for Metastatic GC Stage 4
            transition_matrix_era[18,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[18,24]<- survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 5 (HP+)
            transition_matrix_era[19,22]<- survivor_rates_after20ages[i]
            transition_matrix_era[19,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for diagnosed GC Stage 5 (HP-)
            transition_matrix_era[20,22]<- survivor_rates_after20ages[i]
            transition_matrix_era[20,23]<- 1-survivor_rates_after20ages[i]
            # Update transition probabilities for Metastatic GC Stage 5
            transition_matrix_era[21,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[21,24]<- survivor_rates_after20ages[i]
            # Update transition probabilities for GC Cured state
            transition_matrix_era[22,22]<- survivor_rates_after20ages[i]
            transition_matrix_era[22,23]<- 1-survivor_rates_after20ages[i]
            # Absorbing states (no transitions out)
            transition_matrix_era[23,23]<- 1  # Death from other causes
            transition_matrix_era[24,24]<- 1  # Death from gastric cancer
            transition_matrix_era[25,25]<- 1  # Death from peptic ulcer disease
            
            # Calculate next cycle state distribution
            current_state3 <- state_counts[i, ]  
            next_state <- current_state3 %*% transition_matrix_era  
            state_counts[i+1, ] <- next_state  
            
            # Update HP recurrence rate based on current population prevalence
            current_infected_rate <- sum(state_counts[i+1,1], state_counts[i+1,5], state_counts[i+1,7], state_counts[i+1,10], state_counts[i+1,13], state_counts[i+1,16], state_counts[i+1,19])/
              (sum(state_counts[i+1,1:20]) - sum(state_counts[i+1,9] ,state_counts[i+1,12] ,state_counts[i+1,15] ,state_counts[i+1,18] ))
            if(current_infected_rate >= 0.7){
              HP_recurred <- 0.109
            }else if(current_infected_rate >= 0.5 && current_infected_rate < 0.7 ){
              HP_recurred <- 0.037
            }else if(current_infected_rate >= 0.3 && current_infected_rate < 0.5){
              HP_recurred <- 0.034
            }else{
              HP_recurred <- 0.016
            }
          }
          
          # Move to next screening age
          index_age <- index_age + screen_interval
          
          # Apply intervention at current screening age
          initial_state[3]<- state_counts[index_age,3] + coverage_rate*treatment_uptake*(state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy +  #一线筛查和根除
                                                                                           state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy  +  #二线筛查和根除
                                                                                           state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity*Third_line_treatment_efficacy)  #三线筛查和根除
          
          initial_state[1]<- state_counts[index_age,1] - coverage_rate*treatment_uptake*(state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy +  #一线筛查和根除
                                                                                           state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy  +  #二线筛查和根除
                                                                                           state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity*Third_line_treatment_efficacy)  #三线筛查和根除
          initial_state[2]<- state_counts[index_age,2]
          initial_state[4:25]<- state_counts[index_age,4:25]
          state_counts[index_age, ]<-initial_state
          
          # Calculate costs for this screening round
          cost_intervention[m+1] <- 
            # First line
            (First_line_screen_cost/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]+state_counts[index_age,2]+state_counts[index_age,3])*coverage_rate + 
            (First_line_treatment_cost/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity + (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake + 
            # Second line
            ((Second_line_screen_cost/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity + (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)) +
               (Second_line_treatment_cost/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + ((state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity))  
            )*coverage_rate*treatment_uptake + 
            # Third line
            ((Third_line_screen_cost/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + ((state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity)) +
               (Third_line_treatment_cost/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity +
                                                                              (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy*(1-Third_line_screen_specificity))
            )*coverage_rate*treatment_uptake + 
            # Outpatient costs
            (cost_outpatient/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity + (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake  +  
            (cost_outpatient/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + ((state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity))*coverage_rate*treatment_uptake  +  
            (cost_outpatient/(1+discount_rate)^(index_age-1))*(state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity +
                                                                 (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy*(1-Third_line_screen_specificity))*coverage_rate*treatment_uptake 
          
          # Track intervention volumes
          eradication_number[m+1] <- (state_counts[index_age,1]*First_line_screen_sensitivity + (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake  #一线根除的人数
          screening_number[m+1] <- (state_counts[index_age,1] + state_counts[index_age,2] + state_counts[index_age,3])*coverage_rate  
          
          
          # Calculate productivity loss for this screening round
          cost_intervention_time[m+1] <- (
            # Screening time
            (GDP_per_capita[num_country-1]/(52*workingtime_week)*screen_time/(1+discount_rate)^(index_age-1))*(
              (state_counts[index_age,1]+state_counts[index_age,2]+state_counts[index_age,3])*coverage_rate +
                (state_counts[index_age,1]*First_line_screen_sensitivity + (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity))*coverage_rate*treatment_uptake +
                (state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + ((state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity))*coverage_rate*treatment_uptake
            ) + 
              # Outpatient time
              (coverage_rate*treatment_uptake*GDP_per_capita[num_country-1]/(52*workingtime_week)*outpatient_time/(1+discount_rate)^(index_age-1))*(
                (state_counts[index_age,1]*First_line_screen_sensitivity + (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)) + 
                  (state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity + ((state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy)*(1-Second_line_screen_specificity)) + 
                  (state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*(1-Second_line_treatment_efficacy)*Third_line_screen_sensitivity +
                     (state_counts[index_age,2]+state_counts[index_age,3])*(1-First_line_screen_specificity)*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*First_line_treatment_efficacy*(1-Second_line_screen_specificity)*(1-Third_line_screen_specificity)+state_counts[index_age,1]*First_line_screen_sensitivity*(1-First_line_treatment_efficacy)*Second_line_screen_sensitivity*Second_line_treatment_efficacy*(1-Third_line_screen_specificity))
              )
          )
          
        }else{
          # Simulate remaining lifetime without further screening
          for (i in index_age:num_cycles2) {  
            # Same transition matrix updates as above (omitted for brevity, identical to interval simulation)
            transition_matrix_era[1,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*(1-PUD_incidence_withHP[i])  
            transition_matrix_era[1,5] <- survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*PUD_incidence_withHP[i]
            transition_matrix_era[1,7] <- survivor_rates_after20ages[i]*GC_incidence_withHP[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[1,9] <- survivor_rates_after20ages[i]*GC_incidence_withHP[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[1,23] <- 1-survivor_rates_after20ages[i]
            transition_matrix_era[2,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*infected_rate
            transition_matrix_era[2,2] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*(1-PUD_incidence_withoutHP[i])*(1-infected_rate)
            transition_matrix_era[2,5] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*infected_rate
            transition_matrix_era[2,6] <- survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]*(1-infected_rate)
            transition_matrix_era[2,7] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[2,8] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[2,9] <- survivor_rates_after20ages[i]*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[2,23] <- 1-survivor_rates_after20ages[i]
            transition_matrix_era[3,1] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*(1-PUD_incidence_era[i])*HP_recurred
            transition_matrix_era[3,3] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*(1-PUD_incidence_era[i])*(1-HP_recurred)
            transition_matrix_era[3,5] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*PUD_incidence_era[i]*HP_recurred
            transition_matrix_era[3,4] <- survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*PUD_incidence_era[i]*(1-HP_recurred)
            transition_matrix_era[3,7] <- survivor_rates_after20ages[i]*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*HP_recurred
            transition_matrix_era[3,8] <- survivor_rates_after20ages[i]*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*(1-HP_recurred)
            transition_matrix_era[3,9] <- survivor_rates_after20ages[i]*GC_incidence_era[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[3,23] <- 1-survivor_rates_after20ages[i] 
            
            transition_matrix_era[4,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*(1-PUD_recurred_withoutHP)*HP_recurred
            transition_matrix_era[4,3] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*(1-PUD_recurred_withoutHP)*(1-HP_recurred)
            transition_matrix_era[4,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*PUD_recurred_withoutHP*HP_recurred
            transition_matrix_era[4,4] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*PUD_recurred_withoutHP*(1-HP_recurred)
            transition_matrix_era[4,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*HP_recurred
            transition_matrix_era[4,8] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_era[i]*(1-GC_CFR_withoutHP[i+1])*(1-HP_recurred)
            transition_matrix_era[4,9] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_era[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[4,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[4,25]<- survivor_rates_after20ages[i]*PUD_CFR[i]
            
            transition_matrix_era[5,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*(1-PUD_recurred_withHP)
            transition_matrix_era[5,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*PUD_recurred_withHP
            transition_matrix_era[5,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withHP[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[5,9] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withHP[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[5,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[5,25]<- survivor_rates_after20ages[i]*PUD_CFR[i]
            transition_matrix_era[6,1] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*infected_rate
            transition_matrix_era[6,2] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*(1-PUD_recurred_withoutHP)*(1-infected_rate)
            transition_matrix_era[6,5] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*infected_rate
            transition_matrix_era[6,6] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP*(1-infected_rate)
            transition_matrix_era[6,7] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[6,8] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[6,9] <- survivor_rates_after20ages[i]*(1-PUD_CFR[i])*GC_incidence_withoutHP[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[6,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[6,25]<- survivor_rates_after20ages[i]*PUD_CFR[i]
            transition_matrix_era[7,10]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[7,12]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[7,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[8,10]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[8,11]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[8,12]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[8,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[9,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[9,24]<- survivor_rates_after20ages[i]
            transition_matrix_era[10,13]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[10,15]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[10,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[11,13]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[11,14]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[11,15]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[11,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[12,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[12,24]<- survivor_rates_after20ages[i]
            transition_matrix_era[13,16]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[13,18]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[13,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[14,16]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[14,17]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[14,18]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[14,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[15,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[15,24]<- survivor_rates_after20ages[i]
            transition_matrix_era[16,19]<- survivor_rates_after20ages[i]*(1-GC_CFR_withHP[i+1])
            transition_matrix_era[16,21]<- survivor_rates_after20ages[i]*GC_CFR_withHP[i+1]
            transition_matrix_era[16,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[17,19]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*infected_rate
            transition_matrix_era[17,20]<- survivor_rates_after20ages[i]*(1-GC_CFR_withoutHP[i+1])*(1-infected_rate)
            transition_matrix_era[17,21]<- survivor_rates_after20ages[i]*GC_CFR_withoutHP[i+1]
            transition_matrix_era[17,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[18,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[18,24]<- survivor_rates_after20ages[i]
            transition_matrix_era[19,22]<- survivor_rates_after20ages[i]
            transition_matrix_era[19,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[20,22]<- survivor_rates_after20ages[i]
            transition_matrix_era[20,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[21,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[21,24]<- survivor_rates_after20ages[i]   
            transition_matrix_era[22,22]<- survivor_rates_after20ages[i]
            transition_matrix_era[22,23]<- 1-survivor_rates_after20ages[i]
            transition_matrix_era[23,23]<- 1
            transition_matrix_era[24,24]<- 1
            transition_matrix_era[25,25]<- 1
            
            current_state3 <- state_counts[i, ]  
            next_state <- current_state3 %*% transition_matrix_era  
            state_counts[i+1, ] <- next_state  
            
            # Update HP recurrence rate
            current_infected_rate <- sum(state_counts[i+1,1], state_counts[i+1,5], state_counts[i+1,7], state_counts[i+1,10], state_counts[i+1,13], state_counts[i+1,16], state_counts[i+1,19])/
              (sum(state_counts[i+1,1:20]) - sum(state_counts[i+1,9] ,state_counts[i+1,12] ,state_counts[i+1,15] ,state_counts[i+1,18] ))
            if(current_infected_rate >= 0.7){
              HP_recurred <- 0.109
            }else if(current_infected_rate >= 0.5 && current_infected_rate < 0.7 ){
              HP_recurred <- 0.037
            }else if(current_infected_rate >= 0.3 && current_infected_rate < 0.5){
              HP_recurred <- 0.034
            }else{
              HP_recurred <- 0.016
            }
          }
        }
      }
      
      # Calculate cumulative disease outcomes under intervention
      total_GC_cases <- population_20ages*sum(state_counts[,7:9])
      total_GC_death <- population_20ages*state_counts[num_cycles2+1,24]
      
      # Calculate annual PUD incidence and recurrence
      PUD_incidence <- numeric(length = num_cycles2)
      PUD_recur <- numeric(length = num_cycles2)
      for(i in 1:num_cycles2){
        PUD_incidence[i]<- state_counts[i,1]*survivor_rates_after20ages[i]*(1-GC_incidence_withHP[i])*PUD_incidence_withHP[i] +
          state_counts[i,2]*survivor_rates_after20ages[i]*(1-GC_incidence_withoutHP[i])*PUD_incidence_withoutHP[i]+
          state_counts[i,3]*survivor_rates_after20ages[i]*(1-GC_incidence_era[i])*PUD_incidence_era[i]
        PUD_recur[i] <- state_counts[i,5]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withHP[i])*PUD_recurred_withHP +
          state_counts[i,6]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_withoutHP[i])*PUD_recurred_withoutHP +
          state_counts[i,4]*survivor_rates_after20ages[i]*(1-PUD_CFR[i])*(1-GC_incidence_era[i])*PUD_recurred_withoutHP
      }
      total_PUD_incidence<- population_20ages*sum(PUD_incidence)
      total_PUD_recur <- population_20ages*sum(PUD_recur) 
      total_PUD_death<- population_20ages*state_counts[num_cycles2+1,25]
      
      # Calculate discounted DALYs and costs
      #current_DALY<- numeric(length = num_cycles2+1)
      #current_cost<- numeric(length = num_cycles2+1)
      #productive_life_cost <- numeric(length = num_cycles2+1)
      #cost_treatment_disease <- numeric(length = num_cycles2+1)
      #cost_time_accompany <- numeric(length = num_cycles2+1)
      #cost_labor_disease <- numeric(length = num_cycles2+1)
      
      # Initialize vectors for utility and cost calculations
      correct_burden_DALY <- numeric(length = num_cycles2+1)
      correct_DALY <- numeric(length = num_cycles2+1)
      cost_treatment_disease_Int_correct <- numeric(length = num_cycles2+1)
      cost_time_accompany_Int_correct <- numeric(length = num_cycles2+1)
      cost_labor_disease_Int_correct <- numeric(length = num_cycles2+1)
      productive_life_cost_correct <- numeric(length = num_cycles2+1)
      
      # Calculate annual discounted DALYs and costs
      for(i in 2:(num_cycles2+1)){
        # 1. Half-cycle correction: average state of current cycle
        avg_state <- 0.5 * (state_counts[i,] + state_counts[i-1,])
        # 2. Mid-cycle discount factor (time point t = i-1.5, discount to model start)
        mid_discount_factor <- 1 / (1 + discount_rate)^(i - 1.5)
        # 3. New deaths in current cycle (GC + PUD)
        new_deaths <- sum(state_counts[i,24], state_counts[i,25]) - sum(state_counts[i-1,24], state_counts[i-1,25])
        # 4. Undiscounted remaining life years for mid-cycle deaths (non-negative constraint)
        remaining_years <- max(0, num_cycles2 - (i - 1.5))
        
        # Calculate undiscounted disease burden (DALY)
        correct_burden_DALY[i] <- sum(avg_state * utility_values_era) + new_deaths * remaining_years
        
        # Calculate discounted disease burden (DALY)
        correct_YLD <- sum(avg_state * utility_values_era) * mid_discount_factor
        yll_discount <- 0.5 * (discount_Years_Life_Lost[i] + discount_Years_Life_Lost[i-1])
        correct_YLL <- new_deaths * yll_discount
        correct_DALY[i] <- correct_YLD + correct_YLL
        
        # Calculate disease costs
        cost_treatment_disease_Int_correct[i] <- sum(avg_state * cost_era) * mid_discount_factor
        cost_time_accompany_Int_correct[i] <- sum(avg_state * cost_society_accompany1) * mid_discount_factor
        
        # Patient productivity loss (judged by mid-cycle age, aligned with no-intervention cohort)
        if((i - 1.5) < 45){
          cost_labor_disease_Int_correct[i] <- sum(avg_state * cost_society_patient1) * mid_discount_factor
        }else{
          cost_labor_disease_Int_correct[i] <- 0
        }
        
        # Productivity loss from premature death
        if((i - 1.5) < 45){
          prod_life_discount <- 0.5 * (discount_productive_life[i] + discount_productive_life[i-1])
          productive_life_cost_correct[i] <- new_deaths * prod_life_discount * GDP_per_capita[num_country-1]
        }else{
          productive_life_cost_correct[i] <- 0
        }
      }
      
      
      # Calculate total disease burden (aligned with no-intervention aggregation logic)
      total_burden_DALY1 <- population_20ages * sum(correct_burden_DALY)  # Undiscounted total DALYs
      total_DALY <- population_20ages * sum(correct_DALY)  # Discounted total DALYs
      
      # Cost aggregation
      total_direct_cost_Int <- population_20ages * sum(cost_treatment_disease_Int_correct)
      total_indirect_cost_Int <- population_20ages * sum(c(
        cost_time_accompany_Int_correct,
        cost_labor_disease_Int_correct,
        productive_life_cost_correct
      ))
      
      # Calculate intervention-specific costs
      direct_cost_intervention <- population_20ages*sum(cost_intervention)
      indirect_cost_intervention <- population_20ages*sum(cost_intervention_time)
      
      # Total cost = disease cost + intervention cost + intervention time cost
      disease_cost_Int <- sum(total_direct_cost_Int, total_indirect_cost_Int)
      total_cost <- sum(disease_cost_Int, direct_cost_intervention, indirect_cost_intervention)
      
      
      
      # Calculate Incremental Cost-Effectiveness Ratio (ICER) vs no intervention
      cost_effectiveness <- (total_cost - total_cost2)/(total_DALY2 - total_DALY)
      
      # Economic evaluation based on WHO thresholds
      if(cost_effectiveness < GDP_per_captia){
        evaluation <- "Below"
      }else if(cost_effectiveness > 3*GDP_per_captia){
        evaluation <- "Exceed"
      }else{
        evaluation <- "Exceed"
      }
      
      # Additional threshold evaluations
      if(cost_effectiveness < threshold1){
        evaluation1 <- "Below"
      }else{
        evaluation1 <- "Exceed"
      }
      if(cost_effectiveness < threshold2){
        evaluation2 <- "Below"
      }else{
        evaluation2 <- "Exceed"
      }
      
      #08.1 HP-Attributable Burden Under Intervention #### 
      total_direct_cost_Int_dueto_HP <- total_direct_cost_Int - total_direct_cost_withoutHP
      total_indirect_cost_Int_dueto_HP <- total_indirect_cost_Int - total_indirect_cost_withoutHP
      
      total_GC_cases_Int_dueto_HP <- total_GC_cases - total_GC_cases_withoutHP
      total_GC_death_Int_dueto_HP <- total_GC_death - total_GC_death_withoutHP
      total_PUD_cases_Int_dueto_HP <- (total_PUD_incidence + total_PUD_recur) - (Total_PUD_incidence_rate_withoutHP + total_PUD_recur_withoutHP)
      total_PUD_death_Int_dueto_HP <- total_PUD_death - total_PUD_death_withoutHP
      
      total_burden_DALY1_Int_dueto_HP <- total_burden_DALY1 - total_burden_DALY_withoutHP
      total_DALY1_Int_dueto_HP <- total_DALY - total_DALY_withoutHP
      
      # Compile summary results
      summary_state <- c(total_GC_cases,total_GC_death,total_PUD_incidence + total_PUD_recur, total_PUD_death,total_cost,total_burden_DALY1,total_DALY,cost_effectiveness,evaluation,evaluation1,evaluation2,
                         total_GC_cases_Int_dueto_HP, total_GC_death_Int_dueto_HP, total_PUD_cases_Int_dueto_HP, total_PUD_death_Int_dueto_HP, total_burden_DALY1_Int_dueto_HP, total_DALY1_Int_dueto_HP)
      summary_cost <- c(total_direct_cost_Int_dueto_HP, total_indirect_cost_Int_dueto_HP, total_direct_cost_Int, total_indirect_cost_Int,
                        direct_cost_intervention, indirect_cost_intervention,
                        population_20ages*sum(eradication_number), population_20ages*sum(screening_number), NA, NA, NA, NA)
      
      # Return combined results vector
      return(c(summary_state,summary_cost))
    }
    
    # Compile results for current country: no intervention + 5 screening strategies
    summary_strategy <- c(num_country,SOC, country_name, region, income_level, "No_intervention",total_GC_cases2, total_GC_death2, total_PUD_incidence2 + total_PUD_recur2, total_PUD_death2, total_cost2, total_burden_DALY, total_DALY2, total_direct_cost_noInt, total_indirect_cost_noInt, total_direct_cost_noInt_dueto_HP, total_indirect_cost_noInt_dueto_HP,
                          burden_GC_HP_nointervation, burden_GCdeath_HP_nointervation, burden_PUD_HP_nointervation, burden_PUDdeath_HP_nointervation, burden_HP_DALY_nointervation_undiscounted, burden_HP_DALY_nointervation_discounted, infected_rate,
                          NA, NA, NA, NA, NA,
                          "20 age", model_intervention_multiple(20,100),             # Strategy 1: Screen once at age 20
                          "20 age+40 age", model_intervention_multiple(20,20),       # Strategy 2: Screen at 20 and 40
                          "20、30、40、50 age", model_intervention_multiple(20,10),  # Strategy 3: Screen every 10 years from 20-50
                          "40 age", model_intervention_multiple(40,100),             # Strategy 4: Screen once at age 40
                          "40+50 age", model_intervention_multiple(40,10)            # Strategy 5: Screen at 40 and 50
    )
    
    # Store current country results in global summary matrix
    total_summary_strategy[num_country-1,] <- summary_strategy
  }  # End of country cycle
  
  total_summary_strategy <- as.data.frame(total_summary_strategy)
  
  #09 Global Results Aggregation ##### 
  # Summarizes results across all 185 countries to generate global-level metrics
  
  # Count number of countries where each strategy is cost-effective
  # Rows: 5 intervention strategies; Columns: 4 cost-effectiveness thresholds
  economical_countries_number <- matrix(0,ncol = 4, nrow = 5, byrow = T)
  rownames(economical_countries_number) <- c("20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  colnames(economical_countries_number) <- c("GDP per captial","3 times GDP_per_captia","threshold1","threshold2")
  #cost-effectiveness counts for each strategy
  economical_countries_number[1,1] <- sum(total_summary_strategy$evaluation1 == "Below") ; economical_countries_number[1,2] <- sum(total_summary_strategy$evaluation1 == "Exceed" , total_summary_strategy[,37] == "Below") ;  economical_countries_number[1,3] <- sum(total_summary_strategy$evaluation11 == "Below") ; economical_countries_number[1,4] <- sum(total_summary_strategy$evaluation21 == "Below")
  economical_countries_number[2,1] <- sum(total_summary_strategy$evaluation2 == "Below") ; economical_countries_number[2,2] <- sum(total_summary_strategy$evaluation2 == "Exceed" , total_summary_strategy[,37] == "Below") ;  economical_countries_number[2,3] <- sum(total_summary_strategy$evaluation12 == "Below") ; economical_countries_number[2,4] <- sum(total_summary_strategy$evaluation22 == "Below")
  economical_countries_number[3,1] <- sum(total_summary_strategy$evaluation3 == "Below") ; economical_countries_number[3,2] <- sum(total_summary_strategy$evaluation3 == "Exceed" , total_summary_strategy[,37] == "Below") ;  economical_countries_number[3,3] <- sum(total_summary_strategy$evaluation13 == "Below") ; economical_countries_number[3,4] <- sum(total_summary_strategy$evaluation23 == "Below")
  economical_countries_number[4,1] <- sum(total_summary_strategy$evaluation4 == "Below") ; economical_countries_number[4,2] <- sum(total_summary_strategy$evaluation4 == "Exceed" , total_summary_strategy[,37] == "Below") ;  economical_countries_number[4,3] <- sum(total_summary_strategy$evaluation14 == "Below") ; economical_countries_number[4,4] <- sum(total_summary_strategy$evaluation24 == "Below")
  economical_countries_number[5,1] <- sum(total_summary_strategy$evaluation5 == "Below") ; economical_countries_number[5,2] <- sum(total_summary_strategy$evaluation5 == "Exceed" , total_summary_strategy[,37] == "Below") ;  economical_countries_number[5,3] <- sum(total_summary_strategy$evaluation15 == "Below") ; economical_countries_number[5,4] <- sum(total_summary_strategy$evaluation25 == "Below")
  
  
  
  
  ### Global Cost Summary Matrix
  # Rows: 6 strategies (no intervention + 5 interventions)
  # Columns: Direct cost, Indirect cost, HP-attributable direct cost, HP-attributable indirect cost, Intervention direct cost, Intervention indirect cost
  total_cost_store <- matrix(c(sum(as.numeric(total_summary_strategy$total_direct_cost_noInt)), sum(as.numeric(total_summary_strategy$total_indirect_cost_noInt)), sum(as.numeric(total_summary_strategy$total_direct_cost_noInt_dueto_HP)), sum(as.numeric(total_summary_strategy$total_indirect_cost_noInt_dueto_HP)), 0, 0,
                               sum(as.numeric(total_summary_strategy$total_direct_cost_Int1)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int1)), sum(as.numeric(total_summary_strategy$total_direct_cost_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$direct_cost_intervention1)), sum(as.numeric(total_summary_strategy$indirect_cost_intervention1)),
                               sum(as.numeric(total_summary_strategy$total_direct_cost_Int2)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int2)), sum(as.numeric(total_summary_strategy$total_direct_cost_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$direct_cost_intervention2)), sum(as.numeric(total_summary_strategy$indirect_cost_intervention2)),
                               sum(as.numeric(total_summary_strategy$total_direct_cost_Int3)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int3)), sum(as.numeric(total_summary_strategy$total_direct_cost_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$direct_cost_intervention3)), sum(as.numeric(total_summary_strategy$indirect_cost_intervention3)),
                               sum(as.numeric(total_summary_strategy$total_direct_cost_Int4)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int4)), sum(as.numeric(total_summary_strategy$total_direct_cost_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$direct_cost_intervention4)), sum(as.numeric(total_summary_strategy$indirect_cost_intervention4)),
                               sum(as.numeric(total_summary_strategy$total_direct_cost_Int5)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int5)), sum(as.numeric(total_summary_strategy$total_direct_cost_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$total_indirect_cost_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$direct_cost_intervention5)), sum(as.numeric(total_summary_strategy$indirect_cost_intervention5))
                               
  ), nrow = 6,ncol = 6,byrow = T)
  colnames(total_cost_store) <- c("direct_cost","indirect_cost","direct_cost dueto HP","indirect_cost due to HP","direct_cost_intervention","indirect_cost_intervention")
  rownames(total_cost_store) <- c("No_intervention","20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  
  ### Global Disease Burden Summary Matrix
  # Rows: 6 strategies; Columns: Total cases/deaths/DALYs + HP-attributable cases/deaths/DALYs
  total_burden_store <- matrix(
    c(sum(as.numeric(total_summary_strategy$total_GC_cases_noInt)), sum(as.numeric(total_summary_strategy$total_GC_death_noInt)), sum(as.numeric(total_summary_strategy$total_PUD_case_noInt)),  sum(as.numeric(total_summary_strategy$total_PUD_death_noInt)), sum(as.numeric(total_summary_strategy$total_burden_DALY_noInt)), sum(as.numeric(total_summary_strategy$total_DALY_noInt)), sum(as.numeric(total_summary_strategy$burden_GC_HP_nointervation)), sum(as.numeric(total_summary_strategy$burden_GCdeath_HP_nointervation)), sum(as.numeric(total_summary_strategy$burden_PUD_HP_nointervation)), sum(as.numeric(total_summary_strategy$burden_PUDdeath_HP_nointervation)), sum(as.numeric(total_summary_strategy$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(total_summary_strategy$burden_HP_DALY_nointervation_discounted)), 
      sum(as.numeric(total_summary_strategy$total_GC_cases1)), sum(as.numeric(total_summary_strategy$total_GC_death1)), sum(as.numeric(total_summary_strategy$total_PUD_case1)), sum(as.numeric(total_summary_strategy$total_PUD_death1)), sum(as.numeric(total_summary_strategy$total_burden_DALY11)), sum(as.numeric(total_summary_strategy$total_DALY1)), sum(as.numeric(total_summary_strategy$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$total_GC_death_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(total_summary_strategy$total_DALY1_Int_dueto_HP1)), 
      sum(as.numeric(total_summary_strategy$total_GC_cases2)), sum(as.numeric(total_summary_strategy$total_GC_death2)), sum(as.numeric(total_summary_strategy$total_PUD_case2)), sum(as.numeric(total_summary_strategy$total_PUD_death2)), sum(as.numeric(total_summary_strategy$total_burden_DALY12)), sum(as.numeric(total_summary_strategy$total_DALY2)), sum(as.numeric(total_summary_strategy$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$total_GC_death_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(total_summary_strategy$total_DALY1_Int_dueto_HP2)), 
      sum(as.numeric(total_summary_strategy$total_GC_cases3)), sum(as.numeric(total_summary_strategy$total_GC_death3)), sum(as.numeric(total_summary_strategy$total_PUD_case3)), sum(as.numeric(total_summary_strategy$total_PUD_death3)), sum(as.numeric(total_summary_strategy$total_burden_DALY13)), sum(as.numeric(total_summary_strategy$total_DALY3)), sum(as.numeric(total_summary_strategy$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$total_GC_death_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(total_summary_strategy$total_DALY1_Int_dueto_HP3)), 
      sum(as.numeric(total_summary_strategy$total_GC_cases4)), sum(as.numeric(total_summary_strategy$total_GC_death4)), sum(as.numeric(total_summary_strategy$total_PUD_case4)), sum(as.numeric(total_summary_strategy$total_PUD_death4)), sum(as.numeric(total_summary_strategy$total_burden_DALY14)), sum(as.numeric(total_summary_strategy$total_DALY4)), sum(as.numeric(total_summary_strategy$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$total_GC_death_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(total_summary_strategy$total_DALY1_Int_dueto_HP4)), 
      sum(as.numeric(total_summary_strategy$total_GC_cases5)), sum(as.numeric(total_summary_strategy$total_GC_death5)), sum(as.numeric(total_summary_strategy$total_PUD_case5)), sum(as.numeric(total_summary_strategy$total_PUD_death5)), sum(as.numeric(total_summary_strategy$total_burden_DALY15)), sum(as.numeric(total_summary_strategy$total_DALY5)), sum(as.numeric(total_summary_strategy$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$total_GC_death_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(total_summary_strategy$total_DALY1_Int_dueto_HP5))
      
    ), nrow = 6, ncol = 12, byrow = T)
  
  colnames(total_burden_store) <- c("total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP")
  rownames(total_burden_store) <- c("No_intervention","20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  
  ### Cost-Effectiveness Evaluation Matrix
  # Calculates total costs, incremental costs, total DALYs, incremental DALYs, and ICER for each strategy
  cost_Economic_Evaluation <- matrix(c(
    sum(total_cost_store[1,1:2]), sum(total_cost_store[1,5:6]), 0, total_burden_store[1,6], 0, 0,
    sum(total_cost_store[2,1:2]), sum(total_cost_store[2,5:6]), (sum(total_cost_store[2,1:2])+sum(total_cost_store[2,5:6]))-sum(total_cost_store[1,1:2]), total_burden_store[2,6], total_burden_store[1,6]-total_burden_store[2,6], ((sum(total_cost_store[2,1:2])+sum(total_cost_store[2,5:6]))-sum(total_cost_store[1,1:2]))/(total_burden_store[1,6]-total_burden_store[2,6]),
    sum(total_cost_store[3,1:2]), sum(total_cost_store[3,5:6]), (sum(total_cost_store[3,1:2])+sum(total_cost_store[3,5:6]))-sum(total_cost_store[1,1:2]), total_burden_store[3,6], total_burden_store[1,6]-total_burden_store[3,6], ((sum(total_cost_store[3,1:2])+sum(total_cost_store[3,5:6]))-sum(total_cost_store[1,1:2]))/(total_burden_store[1,6]-total_burden_store[3,6]),
    sum(total_cost_store[4,1:2]), sum(total_cost_store[4,5:6]), (sum(total_cost_store[4,1:2])+sum(total_cost_store[4,5:6]))-sum(total_cost_store[1,1:2]), total_burden_store[4,6], total_burden_store[1,6]-total_burden_store[4,6], ((sum(total_cost_store[4,1:2])+sum(total_cost_store[4,5:6]))-sum(total_cost_store[1,1:2]))/(total_burden_store[1,6]-total_burden_store[4,6]),
    sum(total_cost_store[5,1:2]), sum(total_cost_store[5,5:6]), (sum(total_cost_store[5,1:2])+sum(total_cost_store[5,5:6]))-sum(total_cost_store[1,1:2]), total_burden_store[5,6], total_burden_store[1,6]-total_burden_store[5,6], ((sum(total_cost_store[5,1:2])+sum(total_cost_store[5,5:6]))-sum(total_cost_store[1,1:2]))/(total_burden_store[1,6]-total_burden_store[5,6]),
    sum(total_cost_store[6,1:2]), sum(total_cost_store[6,5:6]), (sum(total_cost_store[6,1:2])+sum(total_cost_store[6,5:6]))-sum(total_cost_store[1,1:2]), total_burden_store[6,6], total_burden_store[1,6]-total_burden_store[6,6], ((sum(total_cost_store[6,1:2])+sum(total_cost_store[6,5:6]))-sum(total_cost_store[1,1:2]))/(total_burden_store[1,6]-total_burden_store[6,6])
  ),nrow = 6,ncol = 6, byrow = T)
  colnames(cost_Economic_Evaluation) <- c("Total costs","intervention costs","Incremental costs","total_DALYs discounted","Incremental DALYs","ICER")
  
  ### Detailed Cost Breakdown Matrix
  # Shows direct, indirect, total, and intervention costs for each strategy
  detail_cost_duetoHP_economic <- matrix(c(
    sum(total_cost_store[1,1]), sum(total_cost_store[1,2]), sum(total_cost_store[1,1:2]), 0, 0,
    sum(total_cost_store[2,1]), sum(total_cost_store[2,2]), sum(total_cost_store[2,1:2]), sum(total_cost_store[2,5]), sum(total_cost_store[2,6]),
    sum(total_cost_store[3,1]), sum(total_cost_store[3,2]), sum(total_cost_store[3,1:2]), sum(total_cost_store[3,5]), sum(total_cost_store[3,6]),
    sum(total_cost_store[4,1]), sum(total_cost_store[4,2]), sum(total_cost_store[4,1:2]), sum(total_cost_store[4,5]), sum(total_cost_store[4,6]),
    sum(total_cost_store[5,1]), sum(total_cost_store[5,2]), sum(total_cost_store[5,1:2]), sum(total_cost_store[5,5]), sum(total_cost_store[5,6]),
    sum(total_cost_store[6,1]), sum(total_cost_store[6,2]), sum(total_cost_store[6,1:2]), sum(total_cost_store[6,5]), sum(total_cost_store[6,6])
  ), nrow = 6, ncol = 5, byrow = T
  )
  
  ### HP-Attributable Burden Reduction Percentage
  # Calculates percentage reduction in HP-related disease burden for each intervention strategy
  burden_HP_reduction <- matrix(c((total_burden_store[1,7]-total_burden_store[2,7])/total_burden_store[1,7], (total_burden_store[1,8]-total_burden_store[2,8])/total_burden_store[1,8], (total_burden_store[1,9]-total_burden_store[2,9])/total_burden_store[1,9], (total_burden_store[1,10]-total_burden_store[2,10])/total_burden_store[1,10], (total_burden_store[1,11]-total_burden_store[2,11])/total_burden_store[1,11],
                                  (total_burden_store[1,7]-total_burden_store[3,7])/total_burden_store[1,7], (total_burden_store[1,8]-total_burden_store[3,8])/total_burden_store[1,8], (total_burden_store[1,9]-total_burden_store[3,9])/total_burden_store[1,9], (total_burden_store[1,10]-total_burden_store[3,10])/total_burden_store[1,10], (total_burden_store[1,11]-total_burden_store[3,11])/total_burden_store[1,11],
                                  (total_burden_store[1,7]-total_burden_store[4,7])/total_burden_store[1,7], (total_burden_store[1,8]-total_burden_store[4,8])/total_burden_store[1,8], (total_burden_store[1,9]-total_burden_store[4,9])/total_burden_store[1,9], (total_burden_store[1,10]-total_burden_store[4,10])/total_burden_store[1,10], (total_burden_store[1,11]-total_burden_store[4,11])/total_burden_store[1,11],
                                  (total_burden_store[1,7]-total_burden_store[5,7])/total_burden_store[1,7], (total_burden_store[1,8]-total_burden_store[5,8])/total_burden_store[1,8], (total_burden_store[1,9]-total_burden_store[5,9])/total_burden_store[1,9], (total_burden_store[1,10]-total_burden_store[5,10])/total_burden_store[1,10], (total_burden_store[1,11]-total_burden_store[5,11])/total_burden_store[1,11],
                                  (total_burden_store[1,7]-total_burden_store[6,7])/total_burden_store[1,7], (total_burden_store[1,8]-total_burden_store[6,8])/total_burden_store[1,8], (total_burden_store[1,9]-total_burden_store[6,9])/total_burden_store[1,9], (total_burden_store[1,10]-total_burden_store[6,10])/total_burden_store[1,10], (total_burden_store[1,11]-total_burden_store[6,11])/total_burden_store[1,11]
  ), nrow = 5, ncol = 5, byrow = T)
  colnames(burden_HP_reduction) <- c("GC cases reduction", "GC death reduction", "PUD incidence reduction", "PUD death reduction" ,"DALY reduction")
  rownames(burden_HP_reduction) <- c("20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  
  
  ### Combined HP-Attributable Burden and Reduction Matrix
  # Shows absolute HP-attributable burden and percentage reduction for each strategy
  global_burden_HP_case_reduction <- matrix(0, ncol = 10, nrow = 6)
  colnames(global_burden_HP_case_reduction) <- c("GC cases","GC reduction","GCdeaths cases","GCdeaths reduction","PUD cases","PUD reduction","PUDdeaths cases","PUDdeaths reduction","DALYs","DALYs reduction")
  rownames(global_burden_HP_case_reduction) <- c("No_intervention","20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  global_burden_HP_case_reduction[,c(1,3,5,7,9)] <- total_burden_store[,c(7,8,9,10,11)]    # Populate absolute burden values
  global_burden_HP_case_reduction[2:6,c(2,4,6,8,10)] <- burden_HP_reduction[,c(1,2,3,4,5)] # Populate percentage reduction values for intervention strategies
  
  ### Total Disease Burden Reduction Percentage
  # Calculates percentage reduction in total (not just HP-attributable) disease burden
  burden_reduction <- matrix(c((total_burden_store[1,1]-total_burden_store[2,1])/total_burden_store[1,1], (total_burden_store[1,2]-total_burden_store[2,2])/total_burden_store[1,2], (total_burden_store[1,3]-total_burden_store[2,3])/total_burden_store[1,3], (total_burden_store[1,4]-total_burden_store[2,4])/total_burden_store[1,4], (total_burden_store[1,5]-total_burden_store[2,5])/total_burden_store[1,5],
                               (total_burden_store[1,1]-total_burden_store[3,1])/total_burden_store[1,1], (total_burden_store[1,2]-total_burden_store[3,2])/total_burden_store[1,2], (total_burden_store[1,3]-total_burden_store[3,3])/total_burden_store[1,3], (total_burden_store[1,4]-total_burden_store[3,4])/total_burden_store[1,4], (total_burden_store[1,5]-total_burden_store[3,5])/total_burden_store[1,5],
                               (total_burden_store[1,1]-total_burden_store[4,1])/total_burden_store[1,1], (total_burden_store[1,2]-total_burden_store[4,2])/total_burden_store[1,2], (total_burden_store[1,3]-total_burden_store[4,3])/total_burden_store[1,3], (total_burden_store[1,4]-total_burden_store[4,4])/total_burden_store[1,4], (total_burden_store[1,5]-total_burden_store[4,5])/total_burden_store[1,5],
                               (total_burden_store[1,1]-total_burden_store[5,1])/total_burden_store[1,1], (total_burden_store[1,2]-total_burden_store[5,2])/total_burden_store[1,2], (total_burden_store[1,3]-total_burden_store[5,3])/total_burden_store[1,3], (total_burden_store[1,4]-total_burden_store[5,4])/total_burden_store[1,4], (total_burden_store[1,5]-total_burden_store[5,5])/total_burden_store[1,5],
                               (total_burden_store[1,1]-total_burden_store[6,1])/total_burden_store[1,1], (total_burden_store[1,2]-total_burden_store[6,2])/total_burden_store[1,2], (total_burden_store[1,3]-total_burden_store[6,3])/total_burden_store[1,3], (total_burden_store[1,4]-total_burden_store[6,4])/total_burden_store[1,4], (total_burden_store[1,5]-total_burden_store[6,5])/total_burden_store[1,5]
  ), nrow = 5, ncol = 5, byrow = T)
  colnames(burden_reduction) <- c("GC cases reduction", "GC death reduction", "PUD incidence reduction", "PUD death reduction" ,"DALY reduction")
  rownames(burden_reduction) <- c("20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  
  ### Combined Total Burden and Reduction Matrix
  # Shows absolute total burden and percentage reduction for each strategy
  global_burden_case_reduction <- matrix(0, ncol = 10, nrow = 6)
  colnames(global_burden_case_reduction) <- c("GC cases","GC reduction","GCdeaths cases","GCdeaths reduction","PUD cases","PUD reduction","PUDdeaths cases","PUDdeaths reduction","DALYs","DALYs reduction")
  rownames(global_burden_case_reduction) <- c("No_intervention","20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  global_burden_case_reduction[,c(1,3,5,7,9)] <- total_burden_store[,c(1,2,3,4,5)]   # Populate absolute total burden values
  global_burden_case_reduction[2:6,c(2,4,6,8,10)] <- burden_reduction[,c(1,2,3,4,5)] # Populate percentage reduction values for intervention strategies
  
  
  ### Absolute Number of total Burden Averted
  # Calculates total number of cases/deaths/DALYs prevented by each intervention strategy
  global_burden_case_number_reduce <- matrix(0, ncol = 5, nrow = 5)
  colnames(global_burden_case_number_reduce) <- c("GC cases","GCdeaths cases","PUD cases","PUDdeaths cases","DALYs")
  rownames(global_burden_case_number_reduce) <- c("20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  global_burden_case_number_reduce[1,] <- total_burden_store[2,c(1,2,3,4,5)] - total_burden_store[1,c(1,2,3,4,5)] ; global_burden_case_number_reduce[2,] <- total_burden_store[3,c(1,2,3,4,5)] - total_burden_store[1,c(1,2,3,4,5)] 
  global_burden_case_number_reduce[3,] <- total_burden_store[4,c(1,2,3,4,5)] - total_burden_store[1,c(1,2,3,4,5)] ; global_burden_case_number_reduce[4,] <- total_burden_store[5,c(1,2,3,4,5)] - total_burden_store[1,c(1,2,3,4,5)] 
  global_burden_case_number_reduce[5,] <- total_burden_store[6,c(1,2,3,4,5)] - total_burden_store[1,c(1,2,3,4,5)] 
  
  
  
  ### Calculate Number Needed to Screen (NNS)
  global_NNS <- c(sum(as.numeric(total_summary_strategy$screening_number1)), sum(as.numeric(total_summary_strategy$screening_number2)), sum(as.numeric(total_summary_strategy$screening_number3)), sum(as.numeric(total_summary_strategy$screening_number4)), sum(as.numeric(total_summary_strategy$screening_number5)))/t(t(-global_burden_case_number_reduce))
  
  
  #10 WHO Region Stratification #####
  # Aggregates results by the 6 WHO geographic regions
  
  # AFR: African Region; AMR: Region of the Americas; EMR: Eastern Mediterranean Region
  # EUR: European Region; SEAR: South-East Asia Region; WPR: Western Pacific Region
  AFR_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,3] == "AFR", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(AFR_data)<- result_colnames
  AMR_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,3] == "AMR", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(AMR_data)<- result_colnames
  EMR_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,3] == "EMR", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(EMR_data)<- result_colnames
  EUR_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,3] == "EUR", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(EUR_data)<- result_colnames
  SEAR_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,3] == "SEAR", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(SEAR_data)<- result_colnames
  WPR_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,3] == "WPR", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(WPR_data)<- result_colnames
  
  a <- 1; b <- 1; c <- 1; d <- 1; e <- 1; f <- 1
  for(i in 1:185){
    if(total_summary_strategy[i,4] == "AFR"){
      AFR_data[a,] <- total_summary_strategy[i,]
      a <- a+1
    }else if(total_summary_strategy[i,4] == "AMR"){
      AMR_data[b,] <- total_summary_strategy[i,]
      b <- b+1
    }else if(total_summary_strategy[i,4] == "EMR"){
      EMR_data[c,] <- total_summary_strategy[i,]
      c <- c+1
    }else if(total_summary_strategy[i,4] == "EUR"){
      EUR_data[d,] <- total_summary_strategy[i,]
      d <- d+1
    }else if(total_summary_strategy[i,4] == "SEAR"){
      SEAR_data[e,] <- total_summary_strategy[i,]
      e <- e+1
    }else if(total_summary_strategy[i,4] == "WPR"){
      WPR_data[f,] <- total_summary_strategy[i,]
      f <- f+1
    }
  }
  
  AFR_data <- as.data.frame(AFR_data); AMR_data <- as.data.frame(AMR_data); EMR_data <- as.data.frame(EMR_data)
  EUR_data <- as.data.frame(EUR_data); SEAR_data <- as.data.frame(SEAR_data); WPR_data <- as.data.frame(WPR_data)
  
  # Aggregate disease burden by WHO region and intervention strategy
  # Rows: 6 WHO regions; Columns: Burden metrics for no intervention + 5 strategies
  WHO_region_burden <- matrix(c(
    
    sum(as.numeric(AFR_data$total_GC_cases_noInt)), sum(as.numeric(AFR_data$total_GC_death_noInt)), sum(as.numeric(AFR_data$total_PUD_case_noInt)),  sum(as.numeric(AFR_data$total_PUD_death_noInt)), sum(as.numeric(AFR_data$total_burden_DALY_noInt)), sum(as.numeric(AFR_data$total_DALY_noInt)), sum(as.numeric(AFR_data$burden_GC_HP_nointervation)), sum(as.numeric(AFR_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(AFR_data$burden_PUD_HP_nointervation)), sum(as.numeric(AFR_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(AFR_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(AFR_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(AFR_data$total_GC_cases1)), sum(as.numeric(AFR_data$total_GC_death1)), sum(as.numeric(AFR_data$total_PUD_case1)), sum(as.numeric(AFR_data$total_PUD_death1)), sum(as.numeric(AFR_data$total_burden_DALY11)), sum(as.numeric(AFR_data$total_DALY1)), sum(as.numeric(AFR_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(AFR_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(AFR_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(AFR_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(AFR_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(AFR_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(AFR_data$total_GC_cases2)), sum(as.numeric(AFR_data$total_GC_death2)), sum(as.numeric(AFR_data$total_PUD_case2)), sum(as.numeric(AFR_data$total_PUD_death2)), sum(as.numeric(AFR_data$total_burden_DALY12)), sum(as.numeric(AFR_data$total_DALY2)), sum(as.numeric(AFR_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(AFR_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(AFR_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(AFR_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(AFR_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(AFR_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(AFR_data$total_GC_cases3)), sum(as.numeric(AFR_data$total_GC_death3)), sum(as.numeric(AFR_data$total_PUD_case3)), sum(as.numeric(AFR_data$total_PUD_death3)), sum(as.numeric(AFR_data$total_burden_DALY13)), sum(as.numeric(AFR_data$total_DALY3)), sum(as.numeric(AFR_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(AFR_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(AFR_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(AFR_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(AFR_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(AFR_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(AFR_data$total_GC_cases4)), sum(as.numeric(AFR_data$total_GC_death4)), sum(as.numeric(AFR_data$total_PUD_case4)), sum(as.numeric(AFR_data$total_PUD_death4)), sum(as.numeric(AFR_data$total_burden_DALY14)), sum(as.numeric(AFR_data$total_DALY4)), sum(as.numeric(AFR_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(AFR_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(AFR_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(AFR_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(AFR_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(AFR_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(AFR_data$total_GC_cases5)), sum(as.numeric(AFR_data$total_GC_death5)), sum(as.numeric(AFR_data$total_PUD_case5)), sum(as.numeric(AFR_data$total_PUD_death5)), sum(as.numeric(AFR_data$total_burden_DALY15)), sum(as.numeric(AFR_data$total_DALY5)), sum(as.numeric(AFR_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(AFR_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(AFR_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(AFR_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(AFR_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(AFR_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(AMR_data$total_GC_cases_noInt)), sum(as.numeric(AMR_data$total_GC_death_noInt)), sum(as.numeric(AMR_data$total_PUD_case_noInt)),  sum(as.numeric(AMR_data$total_PUD_death_noInt)), sum(as.numeric(AMR_data$total_burden_DALY_noInt)), sum(as.numeric(AMR_data$total_DALY_noInt)), sum(as.numeric(AMR_data$burden_GC_HP_nointervation)), sum(as.numeric(AMR_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(AMR_data$burden_PUD_HP_nointervation)), sum(as.numeric(AMR_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(AMR_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(AMR_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(AMR_data$total_GC_cases1)), sum(as.numeric(AMR_data$total_GC_death1)), sum(as.numeric(AMR_data$total_PUD_case1)), sum(as.numeric(AMR_data$total_PUD_death1)), sum(as.numeric(AMR_data$total_burden_DALY11)), sum(as.numeric(AMR_data$total_DALY1)), sum(as.numeric(AMR_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(AMR_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(AMR_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(AMR_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(AMR_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(AMR_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(AMR_data$total_GC_cases2)), sum(as.numeric(AMR_data$total_GC_death2)), sum(as.numeric(AMR_data$total_PUD_case2)), sum(as.numeric(AMR_data$total_PUD_death2)), sum(as.numeric(AMR_data$total_burden_DALY12)), sum(as.numeric(AMR_data$total_DALY2)), sum(as.numeric(AMR_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(AMR_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(AMR_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(AMR_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(AMR_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(AMR_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(AMR_data$total_GC_cases3)), sum(as.numeric(AMR_data$total_GC_death3)), sum(as.numeric(AMR_data$total_PUD_case3)), sum(as.numeric(AMR_data$total_PUD_death3)), sum(as.numeric(AMR_data$total_burden_DALY13)), sum(as.numeric(AMR_data$total_DALY3)), sum(as.numeric(AMR_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(AMR_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(AMR_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(AMR_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(AMR_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(AMR_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(AMR_data$total_GC_cases4)), sum(as.numeric(AMR_data$total_GC_death4)), sum(as.numeric(AMR_data$total_PUD_case4)), sum(as.numeric(AMR_data$total_PUD_death4)), sum(as.numeric(AMR_data$total_burden_DALY14)), sum(as.numeric(AMR_data$total_DALY4)), sum(as.numeric(AMR_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(AMR_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(AMR_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(AMR_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(AMR_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(AMR_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(AMR_data$total_GC_cases5)), sum(as.numeric(AMR_data$total_GC_death5)), sum(as.numeric(AMR_data$total_PUD_case5)), sum(as.numeric(AMR_data$total_PUD_death5)), sum(as.numeric(AMR_data$total_burden_DALY15)), sum(as.numeric(AMR_data$total_DALY5)), sum(as.numeric(AMR_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(AMR_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(AMR_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(AMR_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(AMR_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(AMR_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(EMR_data$total_GC_cases_noInt)), sum(as.numeric(EMR_data$total_GC_death_noInt)), sum(as.numeric(EMR_data$total_PUD_case_noInt)),  sum(as.numeric(EMR_data$total_PUD_death_noInt)), sum(as.numeric(EMR_data$total_burden_DALY_noInt)), sum(as.numeric(EMR_data$total_DALY_noInt)), sum(as.numeric(EMR_data$burden_GC_HP_nointervation)), sum(as.numeric(EMR_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(EMR_data$burden_PUD_HP_nointervation)), sum(as.numeric(EMR_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(EMR_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(EMR_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(EMR_data$total_GC_cases1)), sum(as.numeric(EMR_data$total_GC_death1)), sum(as.numeric(EMR_data$total_PUD_case1)), sum(as.numeric(EMR_data$total_PUD_death1)), sum(as.numeric(EMR_data$total_burden_DALY11)), sum(as.numeric(EMR_data$total_DALY1)), sum(as.numeric(EMR_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(EMR_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(EMR_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(EMR_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(EMR_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(EMR_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(EMR_data$total_GC_cases2)), sum(as.numeric(EMR_data$total_GC_death2)), sum(as.numeric(EMR_data$total_PUD_case2)), sum(as.numeric(EMR_data$total_PUD_death2)), sum(as.numeric(EMR_data$total_burden_DALY12)), sum(as.numeric(EMR_data$total_DALY2)), sum(as.numeric(EMR_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(EMR_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(EMR_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(EMR_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(EMR_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(EMR_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(EMR_data$total_GC_cases3)), sum(as.numeric(EMR_data$total_GC_death3)), sum(as.numeric(EMR_data$total_PUD_case3)), sum(as.numeric(EMR_data$total_PUD_death3)), sum(as.numeric(EMR_data$total_burden_DALY13)), sum(as.numeric(EMR_data$total_DALY3)), sum(as.numeric(EMR_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(EMR_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(EMR_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(EMR_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(EMR_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(EMR_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(EMR_data$total_GC_cases4)), sum(as.numeric(EMR_data$total_GC_death4)), sum(as.numeric(EMR_data$total_PUD_case4)), sum(as.numeric(EMR_data$total_PUD_death4)), sum(as.numeric(EMR_data$total_burden_DALY14)), sum(as.numeric(EMR_data$total_DALY4)), sum(as.numeric(EMR_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(EMR_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(EMR_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(EMR_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(EMR_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(EMR_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(EMR_data$total_GC_cases5)), sum(as.numeric(EMR_data$total_GC_death5)), sum(as.numeric(EMR_data$total_PUD_case5)), sum(as.numeric(EMR_data$total_PUD_death5)), sum(as.numeric(EMR_data$total_burden_DALY15)), sum(as.numeric(EMR_data$total_DALY5)), sum(as.numeric(EMR_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(EMR_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(EMR_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(EMR_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(EMR_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(EMR_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(EUR_data$total_GC_cases_noInt)), sum(as.numeric(EUR_data$total_GC_death_noInt)), sum(as.numeric(EUR_data$total_PUD_case_noInt)),  sum(as.numeric(EUR_data$total_PUD_death_noInt)), sum(as.numeric(EUR_data$total_burden_DALY_noInt)), sum(as.numeric(EUR_data$total_DALY_noInt)), sum(as.numeric(EUR_data$burden_GC_HP_nointervation)), sum(as.numeric(EUR_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(EUR_data$burden_PUD_HP_nointervation)), sum(as.numeric(EUR_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(EUR_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(EUR_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(EUR_data$total_GC_cases1)), sum(as.numeric(EUR_data$total_GC_death1)), sum(as.numeric(EUR_data$total_PUD_case1)), sum(as.numeric(EUR_data$total_PUD_death1)), sum(as.numeric(EUR_data$total_burden_DALY11)), sum(as.numeric(EUR_data$total_DALY1)), sum(as.numeric(EUR_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(EUR_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(EUR_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(EUR_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(EUR_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(EUR_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(EUR_data$total_GC_cases2)), sum(as.numeric(EUR_data$total_GC_death2)), sum(as.numeric(EUR_data$total_PUD_case2)), sum(as.numeric(EUR_data$total_PUD_death2)), sum(as.numeric(EUR_data$total_burden_DALY12)), sum(as.numeric(EUR_data$total_DALY2)), sum(as.numeric(EUR_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(EUR_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(EUR_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(EUR_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(EUR_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(EUR_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(EUR_data$total_GC_cases3)), sum(as.numeric(EUR_data$total_GC_death3)), sum(as.numeric(EUR_data$total_PUD_case3)), sum(as.numeric(EUR_data$total_PUD_death3)), sum(as.numeric(EUR_data$total_burden_DALY13)), sum(as.numeric(EUR_data$total_DALY3)), sum(as.numeric(EUR_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(EUR_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(EUR_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(EUR_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(EUR_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(EUR_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(EUR_data$total_GC_cases4)), sum(as.numeric(EUR_data$total_GC_death4)), sum(as.numeric(EUR_data$total_PUD_case4)), sum(as.numeric(EUR_data$total_PUD_death4)), sum(as.numeric(EUR_data$total_burden_DALY14)), sum(as.numeric(EUR_data$total_DALY4)), sum(as.numeric(EUR_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(EUR_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(EUR_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(EUR_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(EUR_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(EUR_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(EUR_data$total_GC_cases5)), sum(as.numeric(EUR_data$total_GC_death5)), sum(as.numeric(EUR_data$total_PUD_case5)), sum(as.numeric(EUR_data$total_PUD_death5)), sum(as.numeric(EUR_data$total_burden_DALY15)), sum(as.numeric(EUR_data$total_DALY5)), sum(as.numeric(EUR_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(EUR_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(EUR_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(EUR_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(EUR_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(EUR_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(SEAR_data$total_GC_cases_noInt)), sum(as.numeric(SEAR_data$total_GC_death_noInt)), sum(as.numeric(SEAR_data$total_PUD_case_noInt)),  sum(as.numeric(SEAR_data$total_PUD_death_noInt)), sum(as.numeric(SEAR_data$total_burden_DALY_noInt)), sum(as.numeric(SEAR_data$total_DALY_noInt)), sum(as.numeric(SEAR_data$burden_GC_HP_nointervation)), sum(as.numeric(SEAR_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(SEAR_data$burden_PUD_HP_nointervation)), sum(as.numeric(SEAR_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(SEAR_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(SEAR_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(SEAR_data$total_GC_cases1)), sum(as.numeric(SEAR_data$total_GC_death1)), sum(as.numeric(SEAR_data$total_PUD_case1)), sum(as.numeric(SEAR_data$total_PUD_death1)), sum(as.numeric(SEAR_data$total_burden_DALY11)), sum(as.numeric(SEAR_data$total_DALY1)), sum(as.numeric(SEAR_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(SEAR_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(SEAR_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(SEAR_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(SEAR_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(SEAR_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(SEAR_data$total_GC_cases2)), sum(as.numeric(SEAR_data$total_GC_death2)), sum(as.numeric(SEAR_data$total_PUD_case2)), sum(as.numeric(SEAR_data$total_PUD_death2)), sum(as.numeric(SEAR_data$total_burden_DALY12)), sum(as.numeric(SEAR_data$total_DALY2)), sum(as.numeric(SEAR_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(SEAR_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(SEAR_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(SEAR_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(SEAR_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(SEAR_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(SEAR_data$total_GC_cases3)), sum(as.numeric(SEAR_data$total_GC_death3)), sum(as.numeric(SEAR_data$total_PUD_case3)), sum(as.numeric(SEAR_data$total_PUD_death3)), sum(as.numeric(SEAR_data$total_burden_DALY13)), sum(as.numeric(SEAR_data$total_DALY3)), sum(as.numeric(SEAR_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(SEAR_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(SEAR_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(SEAR_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(SEAR_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(SEAR_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(SEAR_data$total_GC_cases4)), sum(as.numeric(SEAR_data$total_GC_death4)), sum(as.numeric(SEAR_data$total_PUD_case4)), sum(as.numeric(SEAR_data$total_PUD_death4)), sum(as.numeric(SEAR_data$total_burden_DALY14)), sum(as.numeric(SEAR_data$total_DALY4)), sum(as.numeric(SEAR_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(SEAR_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(SEAR_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(SEAR_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(SEAR_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(SEAR_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(SEAR_data$total_GC_cases5)), sum(as.numeric(SEAR_data$total_GC_death5)), sum(as.numeric(SEAR_data$total_PUD_case5)), sum(as.numeric(SEAR_data$total_PUD_death5)), sum(as.numeric(SEAR_data$total_burden_DALY15)), sum(as.numeric(SEAR_data$total_DALY5)), sum(as.numeric(SEAR_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(SEAR_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(SEAR_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(SEAR_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(SEAR_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(SEAR_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(WPR_data$total_GC_cases_noInt)), sum(as.numeric(WPR_data$total_GC_death_noInt)), sum(as.numeric(WPR_data$total_PUD_case_noInt)),  sum(as.numeric(WPR_data$total_PUD_death_noInt)), sum(as.numeric(WPR_data$total_burden_DALY_noInt)), sum(as.numeric(WPR_data$total_DALY_noInt)), sum(as.numeric(WPR_data$burden_GC_HP_nointervation)), sum(as.numeric(WPR_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(WPR_data$burden_PUD_HP_nointervation)), sum(as.numeric(WPR_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(WPR_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(WPR_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(WPR_data$total_GC_cases1)), sum(as.numeric(WPR_data$total_GC_death1)), sum(as.numeric(WPR_data$total_PUD_case1)), sum(as.numeric(WPR_data$total_PUD_death1)), sum(as.numeric(WPR_data$total_burden_DALY11)), sum(as.numeric(WPR_data$total_DALY1)), sum(as.numeric(WPR_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(WPR_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(WPR_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(WPR_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(WPR_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(WPR_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(WPR_data$total_GC_cases2)), sum(as.numeric(WPR_data$total_GC_death2)), sum(as.numeric(WPR_data$total_PUD_case2)), sum(as.numeric(WPR_data$total_PUD_death2)), sum(as.numeric(WPR_data$total_burden_DALY12)), sum(as.numeric(WPR_data$total_DALY2)), sum(as.numeric(WPR_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(WPR_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(WPR_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(WPR_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(WPR_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(WPR_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(WPR_data$total_GC_cases3)), sum(as.numeric(WPR_data$total_GC_death3)), sum(as.numeric(WPR_data$total_PUD_case3)), sum(as.numeric(WPR_data$total_PUD_death3)), sum(as.numeric(WPR_data$total_burden_DALY13)), sum(as.numeric(WPR_data$total_DALY3)), sum(as.numeric(WPR_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(WPR_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(WPR_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(WPR_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(WPR_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(WPR_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(WPR_data$total_GC_cases4)), sum(as.numeric(WPR_data$total_GC_death4)), sum(as.numeric(WPR_data$total_PUD_case4)), sum(as.numeric(WPR_data$total_PUD_death4)), sum(as.numeric(WPR_data$total_burden_DALY14)), sum(as.numeric(WPR_data$total_DALY4)), sum(as.numeric(WPR_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(WPR_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(WPR_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(WPR_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(WPR_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(WPR_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(WPR_data$total_GC_cases5)), sum(as.numeric(WPR_data$total_GC_death5)), sum(as.numeric(WPR_data$total_PUD_case5)), sum(as.numeric(WPR_data$total_PUD_death5)), sum(as.numeric(WPR_data$total_burden_DALY15)), sum(as.numeric(WPR_data$total_DALY5)), sum(as.numeric(WPR_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(WPR_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(WPR_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(WPR_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(WPR_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(WPR_data$total_DALY1_Int_dueto_HP5))
  ), nrow = 6, byrow = T)
  colnames(WHO_region_burden) <- c("total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "20 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "20 age+40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "20、30、40、50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "40 age+50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP"
  )
  rownames(WHO_region_burden) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  
  # Calculate Incremental Cost-Effectiveness Ratios (ICER) by WHO region
  WHO_region_ICER <- matrix(c(
    (sum(as.numeric(AFR_data$total_cost1))-sum(as.numeric(AFR_data$total_cost_noInt)))/(sum(as.numeric(AFR_data$total_DALY_noInt))-sum(as.numeric(AFR_data$total_DALY1))), (sum(as.numeric(AFR_data$total_cost2))-sum(as.numeric(AFR_data$total_cost_noInt)))/(sum(as.numeric(AFR_data$total_DALY_noInt))-sum(as.numeric(AFR_data$total_DALY2))), (sum(as.numeric(AFR_data$total_cost3))-sum(as.numeric(AFR_data$total_cost_noInt)))/(sum(as.numeric(AFR_data$total_DALY_noInt))-sum(as.numeric(AFR_data$total_DALY3))),
    (sum(as.numeric(AFR_data$total_cost4))-sum(as.numeric(AFR_data$total_cost_noInt)))/(sum(as.numeric(AFR_data$total_DALY_noInt))-sum(as.numeric(AFR_data$total_DALY4))), (sum(as.numeric(AFR_data$total_cost5))-sum(as.numeric(AFR_data$total_cost_noInt)))/(sum(as.numeric(AFR_data$total_DALY_noInt))-sum(as.numeric(AFR_data$total_DALY5))), 
    (sum(as.numeric(AMR_data$total_cost1))-sum(as.numeric(AMR_data$total_cost_noInt)))/(sum(as.numeric(AMR_data$total_DALY_noInt))-sum(as.numeric(AMR_data$total_DALY1))), (sum(as.numeric(AMR_data$total_cost2))-sum(as.numeric(AMR_data$total_cost_noInt)))/(sum(as.numeric(AMR_data$total_DALY_noInt))-sum(as.numeric(AMR_data$total_DALY2))), (sum(as.numeric(AMR_data$total_cost3))-sum(as.numeric(AMR_data$total_cost_noInt)))/(sum(as.numeric(AMR_data$total_DALY_noInt))-sum(as.numeric(AMR_data$total_DALY3))),
    (sum(as.numeric(AMR_data$total_cost4))-sum(as.numeric(AMR_data$total_cost_noInt)))/(sum(as.numeric(AMR_data$total_DALY_noInt))-sum(as.numeric(AMR_data$total_DALY4))), (sum(as.numeric(AMR_data$total_cost5))-sum(as.numeric(AMR_data$total_cost_noInt)))/(sum(as.numeric(AMR_data$total_DALY_noInt))-sum(as.numeric(AMR_data$total_DALY5))), 
    (sum(as.numeric(EMR_data$total_cost1))-sum(as.numeric(EMR_data$total_cost_noInt)))/(sum(as.numeric(EMR_data$total_DALY_noInt))-sum(as.numeric(EMR_data$total_DALY1))), (sum(as.numeric(EMR_data$total_cost2))-sum(as.numeric(EMR_data$total_cost_noInt)))/(sum(as.numeric(EMR_data$total_DALY_noInt))-sum(as.numeric(EMR_data$total_DALY2))), (sum(as.numeric(EMR_data$total_cost3))-sum(as.numeric(EMR_data$total_cost_noInt)))/(sum(as.numeric(EMR_data$total_DALY_noInt))-sum(as.numeric(EMR_data$total_DALY3))),
    (sum(as.numeric(EMR_data$total_cost4))-sum(as.numeric(EMR_data$total_cost_noInt)))/(sum(as.numeric(EMR_data$total_DALY_noInt))-sum(as.numeric(EMR_data$total_DALY4))), (sum(as.numeric(EMR_data$total_cost5))-sum(as.numeric(EMR_data$total_cost_noInt)))/(sum(as.numeric(EMR_data$total_DALY_noInt))-sum(as.numeric(EMR_data$total_DALY5))), 
    (sum(as.numeric(EUR_data$total_cost1))-sum(as.numeric(EUR_data$total_cost_noInt)))/(sum(as.numeric(EUR_data$total_DALY_noInt))-sum(as.numeric(EUR_data$total_DALY1))), (sum(as.numeric(EUR_data$total_cost2))-sum(as.numeric(EUR_data$total_cost_noInt)))/(sum(as.numeric(EUR_data$total_DALY_noInt))-sum(as.numeric(EUR_data$total_DALY2))), (sum(as.numeric(EUR_data$total_cost3))-sum(as.numeric(EUR_data$total_cost_noInt)))/(sum(as.numeric(EUR_data$total_DALY_noInt))-sum(as.numeric(EUR_data$total_DALY3))),
    (sum(as.numeric(EUR_data$total_cost4))-sum(as.numeric(EUR_data$total_cost_noInt)))/(sum(as.numeric(EUR_data$total_DALY_noInt))-sum(as.numeric(EUR_data$total_DALY4))), (sum(as.numeric(EUR_data$total_cost5))-sum(as.numeric(EUR_data$total_cost_noInt)))/(sum(as.numeric(EUR_data$total_DALY_noInt))-sum(as.numeric(EUR_data$total_DALY5))), 
    (sum(as.numeric(SEAR_data$total_cost1))-sum(as.numeric(SEAR_data$total_cost_noInt)))/(sum(as.numeric(SEAR_data$total_DALY_noInt))-sum(as.numeric(SEAR_data$total_DALY1))), (sum(as.numeric(SEAR_data$total_cost2))-sum(as.numeric(SEAR_data$total_cost_noInt)))/(sum(as.numeric(SEAR_data$total_DALY_noInt))-sum(as.numeric(SEAR_data$total_DALY2))), (sum(as.numeric(SEAR_data$total_cost3))-sum(as.numeric(SEAR_data$total_cost_noInt)))/(sum(as.numeric(SEAR_data$total_DALY_noInt))-sum(as.numeric(SEAR_data$total_DALY3))),
    (sum(as.numeric(SEAR_data$total_cost4))-sum(as.numeric(SEAR_data$total_cost_noInt)))/(sum(as.numeric(SEAR_data$total_DALY_noInt))-sum(as.numeric(SEAR_data$total_DALY4))), (sum(as.numeric(SEAR_data$total_cost5))-sum(as.numeric(SEAR_data$total_cost_noInt)))/(sum(as.numeric(SEAR_data$total_DALY_noInt))-sum(as.numeric(SEAR_data$total_DALY5))), 
    (sum(as.numeric(WPR_data$total_cost1))-sum(as.numeric(WPR_data$total_cost_noInt)))/(sum(as.numeric(WPR_data$total_DALY_noInt))-sum(as.numeric(WPR_data$total_DALY1))), (sum(as.numeric(WPR_data$total_cost2))-sum(as.numeric(WPR_data$total_cost_noInt)))/(sum(as.numeric(WPR_data$total_DALY_noInt))-sum(as.numeric(WPR_data$total_DALY2))), (sum(as.numeric(WPR_data$total_cost3))-sum(as.numeric(WPR_data$total_cost_noInt)))/(sum(as.numeric(WPR_data$total_DALY_noInt))-sum(as.numeric(WPR_data$total_DALY3))),
    (sum(as.numeric(WPR_data$total_cost4))-sum(as.numeric(WPR_data$total_cost_noInt)))/(sum(as.numeric(WPR_data$total_DALY_noInt))-sum(as.numeric(WPR_data$total_DALY4))), (sum(as.numeric(WPR_data$total_cost5))-sum(as.numeric(WPR_data$total_cost_noInt)))/(sum(as.numeric(WPR_data$total_DALY_noInt))-sum(as.numeric(WPR_data$total_DALY5)))
  ), nrow = 6, byrow = T)
  colnames(WHO_region_ICER) <- c("20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  rownames(WHO_region_ICER) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  
  # Calculate regional contribution to global burden reduction， at ages 20, 30, 40, and 50
  WHO_region_burden_reduction <- matrix(c(
    "20、30、40、50 age",(sum(as.numeric(WHO_region_burden[1,1]))-sum(as.numeric(WHO_region_burden[1,40])))/(sum(as.numeric(WHO_region_burden[,1]))-sum(as.numeric(WHO_region_burden[,40]))), (sum(as.numeric(WHO_region_burden[1,2]))-sum(as.numeric(WHO_region_burden[1,41])))/(sum(as.numeric(WHO_region_burden[,2]))-sum(as.numeric(WHO_region_burden[,41]))), (sum(as.numeric(WHO_region_burden[1,3]))-sum(as.numeric(WHO_region_burden[1,42])))/(sum(as.numeric(WHO_region_burden[,3]))-sum(as.numeric(WHO_region_burden[,42]))), (sum(as.numeric(WHO_region_burden[1,4]))-sum(as.numeric(WHO_region_burden[1,43])))/(sum(as.numeric(WHO_region_burden[,4]))-sum(as.numeric(WHO_region_burden[,43]))), (sum(as.numeric(WHO_region_burden[1,5]))-sum(as.numeric(WHO_region_burden[1,44])))/(sum(as.numeric(WHO_region_burden[,5]))-sum(as.numeric(WHO_region_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(WHO_region_burden[2,1]))-sum(as.numeric(WHO_region_burden[2,40])))/(sum(as.numeric(WHO_region_burden[,1]))-sum(as.numeric(WHO_region_burden[,40]))), (sum(as.numeric(WHO_region_burden[2,2]))-sum(as.numeric(WHO_region_burden[2,41])))/(sum(as.numeric(WHO_region_burden[,2]))-sum(as.numeric(WHO_region_burden[,41]))), (sum(as.numeric(WHO_region_burden[2,3]))-sum(as.numeric(WHO_region_burden[2,42])))/(sum(as.numeric(WHO_region_burden[,3]))-sum(as.numeric(WHO_region_burden[,42]))), (sum(as.numeric(WHO_region_burden[2,4]))-sum(as.numeric(WHO_region_burden[2,43])))/(sum(as.numeric(WHO_region_burden[,4]))-sum(as.numeric(WHO_region_burden[,43]))), (sum(as.numeric(WHO_region_burden[2,5]))-sum(as.numeric(WHO_region_burden[2,44])))/(sum(as.numeric(WHO_region_burden[,5]))-sum(as.numeric(WHO_region_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(WHO_region_burden[3,1]))-sum(as.numeric(WHO_region_burden[3,40])))/(sum(as.numeric(WHO_region_burden[,1]))-sum(as.numeric(WHO_region_burden[,40]))), (sum(as.numeric(WHO_region_burden[3,2]))-sum(as.numeric(WHO_region_burden[3,41])))/(sum(as.numeric(WHO_region_burden[,2]))-sum(as.numeric(WHO_region_burden[,41]))), (sum(as.numeric(WHO_region_burden[3,3]))-sum(as.numeric(WHO_region_burden[3,42])))/(sum(as.numeric(WHO_region_burden[,3]))-sum(as.numeric(WHO_region_burden[,42]))), (sum(as.numeric(WHO_region_burden[3,4]))-sum(as.numeric(WHO_region_burden[3,43])))/(sum(as.numeric(WHO_region_burden[,4]))-sum(as.numeric(WHO_region_burden[,43]))), (sum(as.numeric(WHO_region_burden[3,5]))-sum(as.numeric(WHO_region_burden[3,44])))/(sum(as.numeric(WHO_region_burden[,5]))-sum(as.numeric(WHO_region_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(WHO_region_burden[4,1]))-sum(as.numeric(WHO_region_burden[4,40])))/(sum(as.numeric(WHO_region_burden[,1]))-sum(as.numeric(WHO_region_burden[,40]))), (sum(as.numeric(WHO_region_burden[4,2]))-sum(as.numeric(WHO_region_burden[4,41])))/(sum(as.numeric(WHO_region_burden[,2]))-sum(as.numeric(WHO_region_burden[,41]))), (sum(as.numeric(WHO_region_burden[4,3]))-sum(as.numeric(WHO_region_burden[4,42])))/(sum(as.numeric(WHO_region_burden[,3]))-sum(as.numeric(WHO_region_burden[,42]))), (sum(as.numeric(WHO_region_burden[4,4]))-sum(as.numeric(WHO_region_burden[4,43])))/(sum(as.numeric(WHO_region_burden[,4]))-sum(as.numeric(WHO_region_burden[,43]))), (sum(as.numeric(WHO_region_burden[4,5]))-sum(as.numeric(WHO_region_burden[4,44])))/(sum(as.numeric(WHO_region_burden[,5]))-sum(as.numeric(WHO_region_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(WHO_region_burden[5,1]))-sum(as.numeric(WHO_region_burden[5,40])))/(sum(as.numeric(WHO_region_burden[,1]))-sum(as.numeric(WHO_region_burden[,40]))), (sum(as.numeric(WHO_region_burden[5,2]))-sum(as.numeric(WHO_region_burden[5,41])))/(sum(as.numeric(WHO_region_burden[,2]))-sum(as.numeric(WHO_region_burden[,41]))), (sum(as.numeric(WHO_region_burden[5,3]))-sum(as.numeric(WHO_region_burden[5,42])))/(sum(as.numeric(WHO_region_burden[,3]))-sum(as.numeric(WHO_region_burden[,42]))), (sum(as.numeric(WHO_region_burden[5,4]))-sum(as.numeric(WHO_region_burden[5,43])))/(sum(as.numeric(WHO_region_burden[,4]))-sum(as.numeric(WHO_region_burden[,43]))), (sum(as.numeric(WHO_region_burden[5,5]))-sum(as.numeric(WHO_region_burden[5,44])))/(sum(as.numeric(WHO_region_burden[,5]))-sum(as.numeric(WHO_region_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(WHO_region_burden[6,1]))-sum(as.numeric(WHO_region_burden[6,40])))/(sum(as.numeric(WHO_region_burden[,1]))-sum(as.numeric(WHO_region_burden[,40]))), (sum(as.numeric(WHO_region_burden[6,2]))-sum(as.numeric(WHO_region_burden[6,41])))/(sum(as.numeric(WHO_region_burden[,2]))-sum(as.numeric(WHO_region_burden[,41]))), (sum(as.numeric(WHO_region_burden[6,3]))-sum(as.numeric(WHO_region_burden[6,42])))/(sum(as.numeric(WHO_region_burden[,3]))-sum(as.numeric(WHO_region_burden[,42]))), (sum(as.numeric(WHO_region_burden[6,4]))-sum(as.numeric(WHO_region_burden[6,43])))/(sum(as.numeric(WHO_region_burden[,4]))-sum(as.numeric(WHO_region_burden[,43]))), (sum(as.numeric(WHO_region_burden[6,5]))-sum(as.numeric(WHO_region_burden[6,44])))/(sum(as.numeric(WHO_region_burden[,5]))-sum(as.numeric(WHO_region_burden[,44])))
  ), ncol = 6, byrow = TRUE)
  colnames(WHO_region_burden_reduction) <- c("20、30、40、50 age","GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(WHO_region_burden_reduction) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  
  # Calculate absolute number of burden cases averted by WHO region
  WHO_region_reduce_number <- matrix(c(
    (sum(as.numeric(WHO_region_burden[1,1]))-sum(as.numeric(WHO_region_burden[1,40]))), (sum(as.numeric(WHO_region_burden[1,2]))-sum(as.numeric(WHO_region_burden[1,41]))), (sum(as.numeric(WHO_region_burden[1,3]))-sum(as.numeric(WHO_region_burden[1,42]))), (sum(as.numeric(WHO_region_burden[1,4]))-sum(as.numeric(WHO_region_burden[1,43]))), (sum(as.numeric(WHO_region_burden[1,5]))-sum(as.numeric(WHO_region_burden[1,44]))),
    (sum(as.numeric(WHO_region_burden[2,1]))-sum(as.numeric(WHO_region_burden[2,40]))), (sum(as.numeric(WHO_region_burden[2,2]))-sum(as.numeric(WHO_region_burden[2,41]))), (sum(as.numeric(WHO_region_burden[2,3]))-sum(as.numeric(WHO_region_burden[2,42]))), (sum(as.numeric(WHO_region_burden[2,4]))-sum(as.numeric(WHO_region_burden[2,43]))), (sum(as.numeric(WHO_region_burden[2,5]))-sum(as.numeric(WHO_region_burden[2,44]))),
    (sum(as.numeric(WHO_region_burden[3,1]))-sum(as.numeric(WHO_region_burden[3,40]))), (sum(as.numeric(WHO_region_burden[3,2]))-sum(as.numeric(WHO_region_burden[3,41]))), (sum(as.numeric(WHO_region_burden[3,3]))-sum(as.numeric(WHO_region_burden[3,42]))), (sum(as.numeric(WHO_region_burden[3,4]))-sum(as.numeric(WHO_region_burden[3,43]))), (sum(as.numeric(WHO_region_burden[3,5]))-sum(as.numeric(WHO_region_burden[3,44]))),
    (sum(as.numeric(WHO_region_burden[4,1]))-sum(as.numeric(WHO_region_burden[4,40]))), (sum(as.numeric(WHO_region_burden[4,2]))-sum(as.numeric(WHO_region_burden[4,41]))), (sum(as.numeric(WHO_region_burden[4,3]))-sum(as.numeric(WHO_region_burden[4,42]))), (sum(as.numeric(WHO_region_burden[4,4]))-sum(as.numeric(WHO_region_burden[4,43]))), (sum(as.numeric(WHO_region_burden[4,5]))-sum(as.numeric(WHO_region_burden[4,44]))),
    (sum(as.numeric(WHO_region_burden[5,1]))-sum(as.numeric(WHO_region_burden[5,40]))), (sum(as.numeric(WHO_region_burden[5,2]))-sum(as.numeric(WHO_region_burden[5,41]))), (sum(as.numeric(WHO_region_burden[5,3]))-sum(as.numeric(WHO_region_burden[5,42]))), (sum(as.numeric(WHO_region_burden[5,4]))-sum(as.numeric(WHO_region_burden[5,43]))), (sum(as.numeric(WHO_region_burden[5,5]))-sum(as.numeric(WHO_region_burden[5,44]))),
    (sum(as.numeric(WHO_region_burden[6,1]))-sum(as.numeric(WHO_region_burden[6,40]))), (sum(as.numeric(WHO_region_burden[6,2]))-sum(as.numeric(WHO_region_burden[6,41]))), (sum(as.numeric(WHO_region_burden[6,3]))-sum(as.numeric(WHO_region_burden[6,42]))), (sum(as.numeric(WHO_region_burden[6,4]))-sum(as.numeric(WHO_region_burden[6,43]))), (sum(as.numeric(WHO_region_burden[6,5]))-sum(as.numeric(WHO_region_burden[6,44])))
  ), ncol = 5, byrow = TRUE)
  colnames(WHO_region_reduce_number) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(WHO_region_reduce_number) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  
  # Calculate absolute burden averted for 40 age screening strategy, using SAT
  WHO_region_reduce_number_40 <- matrix(c(
    (sum(as.numeric(WHO_region_burden[1,1]))-sum(as.numeric(WHO_region_burden[1,53]))), (sum(as.numeric(WHO_region_burden[1,2]))-sum(as.numeric(WHO_region_burden[1,54]))), (sum(as.numeric(WHO_region_burden[1,3]))-sum(as.numeric(WHO_region_burden[1,55]))), (sum(as.numeric(WHO_region_burden[1,4]))-sum(as.numeric(WHO_region_burden[1,56]))), (sum(as.numeric(WHO_region_burden[1,5]))-sum(as.numeric(WHO_region_burden[1,57]))),
    (sum(as.numeric(WHO_region_burden[2,1]))-sum(as.numeric(WHO_region_burden[2,53]))), (sum(as.numeric(WHO_region_burden[2,2]))-sum(as.numeric(WHO_region_burden[2,54]))), (sum(as.numeric(WHO_region_burden[2,3]))-sum(as.numeric(WHO_region_burden[2,55]))), (sum(as.numeric(WHO_region_burden[2,4]))-sum(as.numeric(WHO_region_burden[2,56]))), (sum(as.numeric(WHO_region_burden[2,5]))-sum(as.numeric(WHO_region_burden[2,57]))),
    (sum(as.numeric(WHO_region_burden[3,1]))-sum(as.numeric(WHO_region_burden[3,53]))), (sum(as.numeric(WHO_region_burden[3,2]))-sum(as.numeric(WHO_region_burden[3,54]))), (sum(as.numeric(WHO_region_burden[3,3]))-sum(as.numeric(WHO_region_burden[3,55]))), (sum(as.numeric(WHO_region_burden[3,4]))-sum(as.numeric(WHO_region_burden[3,56]))), (sum(as.numeric(WHO_region_burden[3,5]))-sum(as.numeric(WHO_region_burden[3,57]))),
    (sum(as.numeric(WHO_region_burden[4,1]))-sum(as.numeric(WHO_region_burden[4,53]))), (sum(as.numeric(WHO_region_burden[4,2]))-sum(as.numeric(WHO_region_burden[4,54]))), (sum(as.numeric(WHO_region_burden[4,3]))-sum(as.numeric(WHO_region_burden[4,55]))), (sum(as.numeric(WHO_region_burden[4,4]))-sum(as.numeric(WHO_region_burden[4,56]))), (sum(as.numeric(WHO_region_burden[4,5]))-sum(as.numeric(WHO_region_burden[4,57]))),
    (sum(as.numeric(WHO_region_burden[5,1]))-sum(as.numeric(WHO_region_burden[5,53]))), (sum(as.numeric(WHO_region_burden[5,2]))-sum(as.numeric(WHO_region_burden[5,54]))), (sum(as.numeric(WHO_region_burden[5,3]))-sum(as.numeric(WHO_region_burden[5,55]))), (sum(as.numeric(WHO_region_burden[5,4]))-sum(as.numeric(WHO_region_burden[5,56]))), (sum(as.numeric(WHO_region_burden[5,5]))-sum(as.numeric(WHO_region_burden[5,57]))),
    (sum(as.numeric(WHO_region_burden[6,1]))-sum(as.numeric(WHO_region_burden[6,53]))), (sum(as.numeric(WHO_region_burden[6,2]))-sum(as.numeric(WHO_region_burden[6,54]))), (sum(as.numeric(WHO_region_burden[6,3]))-sum(as.numeric(WHO_region_burden[6,55]))), (sum(as.numeric(WHO_region_burden[6,4]))-sum(as.numeric(WHO_region_burden[6,56]))), (sum(as.numeric(WHO_region_burden[6,5]))-sum(as.numeric(WHO_region_burden[6,57])))
  ), ncol = 5, byrow = TRUE)
  colnames(WHO_region_reduce_number_40) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(WHO_region_reduce_number_40) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  
  # Calculate Number Needed to Screen (NNS)
  # For single screening at age 40 strategy
  WHO_NNS <- matrix(0, ncol = 5 ,nrow = 6, byrow = TRUE)
  colnames(WHO_NNS) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(WHO_NNS) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  WHO_NNS[1,] <- sum(as.numeric(AFR_data$screening_number4))/WHO_region_reduce_number_40[1,]
  WHO_NNS[2,] <- sum(as.numeric(AMR_data$screening_number4))/WHO_region_reduce_number_40[2,]
  WHO_NNS[3,] <- sum(as.numeric(EMR_data$screening_number4))/WHO_region_reduce_number_40[3,]
  WHO_NNS[4,] <- sum(as.numeric(EUR_data$screening_number4))/WHO_region_reduce_number_40[4,]
  WHO_NNS[5,] <- sum(as.numeric(SEAR_data$screening_number4))/WHO_region_reduce_number_40[5,]
  WHO_NNS[6,] <- sum(as.numeric(WPR_data$screening_number4))/WHO_region_reduce_number_40[6,]
  
  # Calculate total population aged 20 by WHO region
  AFR_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"2" == "AFR"])) ; AMR_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"2" == "AMR"]))
  EMR_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"2" == "EMR"])) ; EUR_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"2" == "EUR"]))
  SEAR_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"2" == "SEAR"])) ; WPR_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"2" == "WPR"]))
  
  # Calculate per capita discounted cost and DALY burden by WHO region and strategy
  WHO_region_discounted_DALY_cost_HPburden <- matrix(c(sum(as.numeric(AFR_data$total_cost_noInt))/AFR_20ages_number , sum(as.numeric(AFR_data$total_DALY_noInt))/AFR_20ages_number, "20 age", sum(as.numeric(AFR_data$total_cost1))/AFR_20ages_number , sum(as.numeric(AFR_data$total_DALY1))/AFR_20ages_number,
                                                       "20+40 age", sum(as.numeric(AFR_data$total_cost2))/AFR_20ages_number , sum(as.numeric(AFR_data$total_DALY2))/AFR_20ages_number, "20、30、40、50 age", sum(as.numeric(AFR_data$total_cost3))/AFR_20ages_number , sum(as.numeric(AFR_data$total_DALY3))/AFR_20ages_number,
                                                       "40 age",  sum(as.numeric(AFR_data$total_cost4))/AFR_20ages_number , sum(as.numeric(AFR_data$total_DALY4))/AFR_20ages_number, "40+50 age",  sum(as.numeric(AFR_data$total_cost5))/AFR_20ages_number , sum(as.numeric(AFR_data$total_DALY5))/AFR_20ages_number,
                                                       
                                                       sum(as.numeric(AMR_data$total_cost_noInt))/AMR_20ages_number , sum(as.numeric(AMR_data$total_DALY_noInt))/AMR_20ages_number, "20 age", sum(as.numeric(AMR_data$total_cost1))/AMR_20ages_number , sum(as.numeric(AMR_data$total_DALY1))/AMR_20ages_number,
                                                       "20+40 age", sum(as.numeric(AMR_data$total_cost2))/AMR_20ages_number , sum(as.numeric(AMR_data$total_DALY2))/AMR_20ages_number, "20、30、40、50 age", sum(as.numeric(AMR_data$total_cost3))/AMR_20ages_number , sum(as.numeric(AMR_data$total_DALY3))/AMR_20ages_number,
                                                       "40 age",  sum(as.numeric(AMR_data$total_cost4))/AMR_20ages_number , sum(as.numeric(AMR_data$total_DALY4))/AMR_20ages_number, "40+50 age",  sum(as.numeric(AMR_data$total_cost5))/AMR_20ages_number , sum(as.numeric(AMR_data$total_DALY5))/AMR_20ages_number,
                                                       
                                                       sum(as.numeric(EMR_data$total_cost_noInt))/EMR_20ages_number , sum(as.numeric(EMR_data$total_DALY_noInt))/EMR_20ages_number, "20 age", sum(as.numeric(EMR_data$total_cost1))/EMR_20ages_number , sum(as.numeric(EMR_data$total_DALY1))/EMR_20ages_number,
                                                       "20+40 age", sum(as.numeric(EMR_data$total_cost2))/EMR_20ages_number , sum(as.numeric(EMR_data$total_DALY2))/EMR_20ages_number, "20、30、40、50 age", sum(as.numeric(EMR_data$total_cost3))/EMR_20ages_number , sum(as.numeric(EMR_data$total_DALY3))/EMR_20ages_number,
                                                       "40 age",  sum(as.numeric(EMR_data$total_cost4))/EMR_20ages_number , sum(as.numeric(EMR_data$total_DALY4))/EMR_20ages_number, "40+50 age",  sum(as.numeric(EMR_data$total_cost5))/EMR_20ages_number , sum(as.numeric(EMR_data$total_DALY5))/EMR_20ages_number,
                                                       
                                                       sum(as.numeric(EUR_data$total_cost_noInt))/EUR_20ages_number , sum(as.numeric(EUR_data$total_DALY_noInt))/EUR_20ages_number, "20 age", sum(as.numeric(EUR_data$total_cost1))/EUR_20ages_number , sum(as.numeric(EUR_data$total_DALY1))/EUR_20ages_number,
                                                       "20+40 age", sum(as.numeric(EUR_data$total_cost2))/EUR_20ages_number , sum(as.numeric(EUR_data$total_DALY2))/EUR_20ages_number, "20、30、40、50 age", sum(as.numeric(EUR_data$total_cost3))/EUR_20ages_number , sum(as.numeric(EUR_data$total_DALY3))/EUR_20ages_number,
                                                       "40 age",  sum(as.numeric(EUR_data$total_cost4))/EUR_20ages_number , sum(as.numeric(EUR_data$total_DALY4))/EUR_20ages_number, "40+50 age",  sum(as.numeric(EUR_data$total_cost5))/EUR_20ages_number , sum(as.numeric(EUR_data$total_DALY5))/EUR_20ages_number,
                                                       
                                                       sum(as.numeric(SEAR_data$total_cost_noInt))/SEAR_20ages_number , sum(as.numeric(SEAR_data$total_DALY_noInt))/SEAR_20ages_number, "20 age", sum(as.numeric(SEAR_data$total_cost1))/SEAR_20ages_number , sum(as.numeric(SEAR_data$total_DALY1))/SEAR_20ages_number,
                                                       "20+40 age", sum(as.numeric(SEAR_data$total_cost2))/SEAR_20ages_number , sum(as.numeric(SEAR_data$total_DALY2))/SEAR_20ages_number, "20、30、40、50 age", sum(as.numeric(SEAR_data$total_cost3))/SEAR_20ages_number , sum(as.numeric(SEAR_data$total_DALY3))/SEAR_20ages_number,
                                                       "40 age",  sum(as.numeric(SEAR_data$total_cost4))/SEAR_20ages_number , sum(as.numeric(SEAR_data$total_DALY4))/SEAR_20ages_number, "40+50 age",  sum(as.numeric(SEAR_data$total_cost5))/SEAR_20ages_number , sum(as.numeric(SEAR_data$total_DALY5))/SEAR_20ages_number,
                                                       
                                                       sum(as.numeric(WPR_data$total_cost_noInt))/WPR_20ages_number , sum(as.numeric(WPR_data$total_DALY_noInt))/WPR_20ages_number, "20 age", sum(as.numeric(WPR_data$total_cost1))/WPR_20ages_number , sum(as.numeric(WPR_data$total_DALY1))/WPR_20ages_number,
                                                       "20+40 age", sum(as.numeric(WPR_data$total_cost2))/WPR_20ages_number , sum(as.numeric(WPR_data$total_DALY2))/WPR_20ages_number, "20、30、40、50 age", sum(as.numeric(WPR_data$total_cost3))/WPR_20ages_number , sum(as.numeric(WPR_data$total_DALY3))/WPR_20ages_number,
                                                       "40 age",  sum(as.numeric(WPR_data$total_cost4))/WPR_20ages_number , sum(as.numeric(WPR_data$total_DALY4))/WPR_20ages_number, "40+50 age",  sum(as.numeric(WPR_data$total_cost5))/WPR_20ages_number , sum(as.numeric(WPR_data$total_DALY5))/WPR_20ages_number
  ), nrow = 6 ,byrow = T)
  rownames(WHO_region_discounted_DALY_cost_HPburden) <- c("AFR","AMR","EMR","EUR","SEAR","WPR")
  colnames(WHO_region_discounted_DALY_cost_HPburden) <- c("discounted_cost_HP","discounted_DALY_HP","20 age","discounted_cost_HP","discounted_DALY_HP","20+40 age","discounted_cost_HP","discounted_DALY_HP","20、30、40、50 age","discounted_cost_HP","discounted_DALY_HP","40 age","discounted_cost_HP","discounted_DALY_HP","40+50 age","discounted_cost_HP","discounted_DALY_HP")
  
  
  
  
  #11 World Bank Income Group Stratification  #####
  # Aggregates results by the 4 World Bank income levels
  
  # HIC: High Income; UMIC: Upper Middle Income; LMIC: Lower Middle Income; LIC: Low Income
  HIC_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,4] == "High income", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(HIC_data)<- result_colnames
  UMIC_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,4] == "Upper middle income", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(UMIC_data)<- result_colnames
  LMIC_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,4] == "Lower middle income", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(LMIC_data)<- result_colnames
  LIC_data <- as.data.frame(matrix(0,nrow = sum(total_summary_strategy[,4] == "Low income", na.rm = TRUE), byrow = TRUE,ncol=179))
  colnames(LIC_data)<- result_colnames
  
  a <- 1; b <- 1; c <- 1; d <- 1
  for(i in 1:185){
    if(total_summary_strategy[i,5] == "High income"){
      HIC_data[a,] <- total_summary_strategy[i,]
      a <- a+1
    }else if(total_summary_strategy[i,5] == "Upper middle income"){
      UMIC_data[b,] <- total_summary_strategy[i,]
      b <- b+1
    }else if(total_summary_strategy[i,5] == "Lower middle income"){
      LMIC_data[c,] <- total_summary_strategy[i,]
      c <- c+1
    }else if(total_summary_strategy[i,5] == "Low income"){
      LIC_data[d,] <- total_summary_strategy[i,]
      d <- d+1
    }
  }
  HIC_data <- as.data.frame(HIC_data); UMIC_data <- as.data.frame(UMIC_data); LMIC_data <- as.data.frame(LMIC_data); LIC_data <- as.data.frame(LIC_data)
  
  # Aggregate disease burden by World Bank income group and intervention strategy
  # Rows: 4 income groups; Columns: Burden metrics for no intervention + 5 strategies
  world_bank_burden <- matrix(c(
    sum(as.numeric(HIC_data$total_GC_cases_noInt)), sum(as.numeric(HIC_data$total_GC_death_noInt)), sum(as.numeric(HIC_data$total_PUD_case_noInt)),  sum(as.numeric(HIC_data$total_PUD_death_noInt)), sum(as.numeric(HIC_data$total_burden_DALY_noInt)), sum(as.numeric(HIC_data$total_DALY_noInt)), sum(as.numeric(HIC_data$burden_GC_HP_nointervation)), sum(as.numeric(HIC_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(HIC_data$burden_PUD_HP_nointervation)), sum(as.numeric(HIC_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(HIC_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(HIC_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(HIC_data$total_GC_cases1)), sum(as.numeric(HIC_data$total_GC_death1)), sum(as.numeric(HIC_data$total_PUD_case1)), sum(as.numeric(HIC_data$total_PUD_death1)), sum(as.numeric(HIC_data$total_burden_DALY11)), sum(as.numeric(HIC_data$total_DALY1)), sum(as.numeric(HIC_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(HIC_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(HIC_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(HIC_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(HIC_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(HIC_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(HIC_data$total_GC_cases2)), sum(as.numeric(HIC_data$total_GC_death2)), sum(as.numeric(HIC_data$total_PUD_case2)), sum(as.numeric(HIC_data$total_PUD_death2)), sum(as.numeric(HIC_data$total_burden_DALY12)), sum(as.numeric(HIC_data$total_DALY2)), sum(as.numeric(HIC_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(HIC_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(HIC_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(HIC_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(HIC_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(HIC_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(HIC_data$total_GC_cases3)), sum(as.numeric(HIC_data$total_GC_death3)), sum(as.numeric(HIC_data$total_PUD_case3)), sum(as.numeric(HIC_data$total_PUD_death3)), sum(as.numeric(HIC_data$total_burden_DALY13)), sum(as.numeric(HIC_data$total_DALY3)), sum(as.numeric(HIC_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(HIC_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(HIC_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(HIC_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(HIC_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(HIC_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(HIC_data$total_GC_cases4)), sum(as.numeric(HIC_data$total_GC_death4)), sum(as.numeric(HIC_data$total_PUD_case4)), sum(as.numeric(HIC_data$total_PUD_death4)), sum(as.numeric(HIC_data$total_burden_DALY14)), sum(as.numeric(HIC_data$total_DALY4)), sum(as.numeric(HIC_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(HIC_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(HIC_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(HIC_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(HIC_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(HIC_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(HIC_data$total_GC_cases5)), sum(as.numeric(HIC_data$total_GC_death5)), sum(as.numeric(HIC_data$total_PUD_case5)), sum(as.numeric(HIC_data$total_PUD_death5)), sum(as.numeric(HIC_data$total_burden_DALY15)), sum(as.numeric(HIC_data$total_DALY5)), sum(as.numeric(HIC_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(HIC_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(HIC_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(HIC_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(HIC_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(HIC_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(UMIC_data$total_GC_cases_noInt)), sum(as.numeric(UMIC_data$total_GC_death_noInt)), sum(as.numeric(UMIC_data$total_PUD_case_noInt)),  sum(as.numeric(UMIC_data$total_PUD_death_noInt)), sum(as.numeric(UMIC_data$total_burden_DALY_noInt)), sum(as.numeric(UMIC_data$total_DALY_noInt)), sum(as.numeric(UMIC_data$burden_GC_HP_nointervation)), sum(as.numeric(UMIC_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(UMIC_data$burden_PUD_HP_nointervation)), sum(as.numeric(UMIC_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(UMIC_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(UMIC_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(UMIC_data$total_GC_cases1)), sum(as.numeric(UMIC_data$total_GC_death1)), sum(as.numeric(UMIC_data$total_PUD_case1)), sum(as.numeric(UMIC_data$total_PUD_death1)), sum(as.numeric(UMIC_data$total_burden_DALY11)), sum(as.numeric(UMIC_data$total_DALY1)), sum(as.numeric(UMIC_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(UMIC_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(UMIC_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(UMIC_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(UMIC_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(UMIC_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(UMIC_data$total_GC_cases2)), sum(as.numeric(UMIC_data$total_GC_death2)), sum(as.numeric(UMIC_data$total_PUD_case2)), sum(as.numeric(UMIC_data$total_PUD_death2)), sum(as.numeric(UMIC_data$total_burden_DALY12)), sum(as.numeric(UMIC_data$total_DALY2)), sum(as.numeric(UMIC_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(UMIC_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(UMIC_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(UMIC_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(UMIC_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(UMIC_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(UMIC_data$total_GC_cases3)), sum(as.numeric(UMIC_data$total_GC_death3)), sum(as.numeric(UMIC_data$total_PUD_case3)), sum(as.numeric(UMIC_data$total_PUD_death3)), sum(as.numeric(UMIC_data$total_burden_DALY13)), sum(as.numeric(UMIC_data$total_DALY3)), sum(as.numeric(UMIC_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(UMIC_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(UMIC_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(UMIC_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(UMIC_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(UMIC_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(UMIC_data$total_GC_cases4)), sum(as.numeric(UMIC_data$total_GC_death4)), sum(as.numeric(UMIC_data$total_PUD_case4)), sum(as.numeric(UMIC_data$total_PUD_death4)), sum(as.numeric(UMIC_data$total_burden_DALY14)), sum(as.numeric(UMIC_data$total_DALY4)), sum(as.numeric(UMIC_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(UMIC_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(UMIC_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(UMIC_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(UMIC_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(UMIC_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(UMIC_data$total_GC_cases5)), sum(as.numeric(UMIC_data$total_GC_death5)), sum(as.numeric(UMIC_data$total_PUD_case5)), sum(as.numeric(UMIC_data$total_PUD_death5)), sum(as.numeric(UMIC_data$total_burden_DALY15)), sum(as.numeric(UMIC_data$total_DALY5)), sum(as.numeric(UMIC_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(UMIC_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(UMIC_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(UMIC_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(UMIC_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(UMIC_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(LMIC_data$total_GC_cases_noInt)), sum(as.numeric(LMIC_data$total_GC_death_noInt)), sum(as.numeric(LMIC_data$total_PUD_case_noInt)),  sum(as.numeric(LMIC_data$total_PUD_death_noInt)), sum(as.numeric(LMIC_data$total_burden_DALY_noInt)), sum(as.numeric(LMIC_data$total_DALY_noInt)), sum(as.numeric(LMIC_data$burden_GC_HP_nointervation)), sum(as.numeric(LMIC_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(LMIC_data$burden_PUD_HP_nointervation)), sum(as.numeric(LMIC_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(LMIC_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(LMIC_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(LMIC_data$total_GC_cases1)), sum(as.numeric(LMIC_data$total_GC_death1)), sum(as.numeric(LMIC_data$total_PUD_case1)), sum(as.numeric(LMIC_data$total_PUD_death1)), sum(as.numeric(LMIC_data$total_burden_DALY11)), sum(as.numeric(LMIC_data$total_DALY1)), sum(as.numeric(LMIC_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(LMIC_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(LMIC_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(LMIC_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(LMIC_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(LMIC_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(LMIC_data$total_GC_cases2)), sum(as.numeric(LMIC_data$total_GC_death2)), sum(as.numeric(LMIC_data$total_PUD_case2)), sum(as.numeric(LMIC_data$total_PUD_death2)), sum(as.numeric(LMIC_data$total_burden_DALY12)), sum(as.numeric(LMIC_data$total_DALY2)), sum(as.numeric(LMIC_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(LMIC_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(LMIC_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(LMIC_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(LMIC_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(LMIC_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(LMIC_data$total_GC_cases3)), sum(as.numeric(LMIC_data$total_GC_death3)), sum(as.numeric(LMIC_data$total_PUD_case3)), sum(as.numeric(LMIC_data$total_PUD_death3)), sum(as.numeric(LMIC_data$total_burden_DALY13)), sum(as.numeric(LMIC_data$total_DALY3)), sum(as.numeric(LMIC_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(LMIC_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(LMIC_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(LMIC_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(LMIC_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(LMIC_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(LMIC_data$total_GC_cases4)), sum(as.numeric(LMIC_data$total_GC_death4)), sum(as.numeric(LMIC_data$total_PUD_case4)), sum(as.numeric(LMIC_data$total_PUD_death4)), sum(as.numeric(LMIC_data$total_burden_DALY14)), sum(as.numeric(LMIC_data$total_DALY4)), sum(as.numeric(LMIC_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(LMIC_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(LMIC_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(LMIC_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(LMIC_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(LMIC_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(LMIC_data$total_GC_cases5)), sum(as.numeric(LMIC_data$total_GC_death5)), sum(as.numeric(LMIC_data$total_PUD_case5)), sum(as.numeric(LMIC_data$total_PUD_death5)), sum(as.numeric(LMIC_data$total_burden_DALY15)), sum(as.numeric(LMIC_data$total_DALY5)), sum(as.numeric(LMIC_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(LMIC_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(LMIC_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(LMIC_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(LMIC_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(LMIC_data$total_DALY1_Int_dueto_HP5)),
    
    sum(as.numeric(LIC_data$total_GC_cases_noInt)), sum(as.numeric(LIC_data$total_GC_death_noInt)), sum(as.numeric(LIC_data$total_PUD_case_noInt)),  sum(as.numeric(LIC_data$total_PUD_death_noInt)), sum(as.numeric(LIC_data$total_burden_DALY_noInt)), sum(as.numeric(LIC_data$total_DALY_noInt)), sum(as.numeric(LIC_data$burden_GC_HP_nointervation)), sum(as.numeric(LIC_data$burden_GCdeath_HP_nointervation)), sum(as.numeric(LIC_data$burden_PUD_HP_nointervation)), sum(as.numeric(LIC_data$burden_PUDdeath_HP_nointervation)), sum(as.numeric(LIC_data$burden_HP_DALY_nointervation_undiscounted)), sum(as.numeric(LIC_data$burden_HP_DALY_nointervation_discounted)), 
    "20 age",sum(as.numeric(LIC_data$total_GC_cases1)), sum(as.numeric(LIC_data$total_GC_death1)), sum(as.numeric(LIC_data$total_PUD_case1)), sum(as.numeric(LIC_data$total_PUD_death1)), sum(as.numeric(LIC_data$total_burden_DALY11)), sum(as.numeric(LIC_data$total_DALY1)), sum(as.numeric(LIC_data$total_GC_cases_Int_dueto_HP1)), sum(as.numeric(LIC_data$total_GC_death_Int_dueto_HP1)), sum(as.numeric(LIC_data$total_PUD_cases_Int_dueto_HP1)), sum(as.numeric(LIC_data$total_PUD_death_Int_dueto_HP1)), sum(as.numeric(LIC_data$total_burden_DALY1_Int_dueto_HP1)), sum(as.numeric(LIC_data$total_DALY1_Int_dueto_HP1)), 
    "20 age+40 age",sum(as.numeric(LIC_data$total_GC_cases2)), sum(as.numeric(LIC_data$total_GC_death2)), sum(as.numeric(LIC_data$total_PUD_case2)), sum(as.numeric(LIC_data$total_PUD_death2)), sum(as.numeric(LIC_data$total_burden_DALY12)), sum(as.numeric(LIC_data$total_DALY2)), sum(as.numeric(LIC_data$total_GC_cases_Int_dueto_HP2)), sum(as.numeric(LIC_data$total_GC_death_Int_dueto_HP2)), sum(as.numeric(LIC_data$total_PUD_cases_Int_dueto_HP2)), sum(as.numeric(LIC_data$total_PUD_death_Int_dueto_HP2)), sum(as.numeric(LIC_data$total_burden_DALY1_Int_dueto_HP2)), sum(as.numeric(LIC_data$total_DALY1_Int_dueto_HP2)), 
    "20、30、40、50 age",sum(as.numeric(LIC_data$total_GC_cases3)), sum(as.numeric(LIC_data$total_GC_death3)), sum(as.numeric(LIC_data$total_PUD_case3)), sum(as.numeric(LIC_data$total_PUD_death3)), sum(as.numeric(LIC_data$total_burden_DALY13)), sum(as.numeric(LIC_data$total_DALY3)), sum(as.numeric(LIC_data$total_GC_cases_Int_dueto_HP3)), sum(as.numeric(LIC_data$total_GC_death_Int_dueto_HP3)), sum(as.numeric(LIC_data$total_PUD_cases_Int_dueto_HP3)), sum(as.numeric(LIC_data$total_PUD_death_Int_dueto_HP3)), sum(as.numeric(LIC_data$total_burden_DALY1_Int_dueto_HP3)), sum(as.numeric(LIC_data$total_DALY1_Int_dueto_HP3)), 
    "40 age",sum(as.numeric(LIC_data$total_GC_cases4)), sum(as.numeric(LIC_data$total_GC_death4)), sum(as.numeric(LIC_data$total_PUD_case4)), sum(as.numeric(LIC_data$total_PUD_death4)), sum(as.numeric(LIC_data$total_burden_DALY14)), sum(as.numeric(LIC_data$total_DALY4)), sum(as.numeric(LIC_data$total_GC_cases_Int_dueto_HP4)), sum(as.numeric(LIC_data$total_GC_death_Int_dueto_HP4)), sum(as.numeric(LIC_data$total_PUD_cases_Int_dueto_HP4)), sum(as.numeric(LIC_data$total_PUD_death_Int_dueto_HP4)), sum(as.numeric(LIC_data$total_burden_DALY1_Int_dueto_HP4)), sum(as.numeric(LIC_data$total_DALY1_Int_dueto_HP4)), 
    "40 age+50 age",sum(as.numeric(LIC_data$total_GC_cases5)), sum(as.numeric(LIC_data$total_GC_death5)), sum(as.numeric(LIC_data$total_PUD_case5)), sum(as.numeric(LIC_data$total_PUD_death5)), sum(as.numeric(LIC_data$total_burden_DALY15)), sum(as.numeric(LIC_data$total_DALY5)), sum(as.numeric(LIC_data$total_GC_cases_Int_dueto_HP5)), sum(as.numeric(LIC_data$total_GC_death_Int_dueto_HP5)), sum(as.numeric(LIC_data$total_PUD_cases_Int_dueto_HP5)), sum(as.numeric(LIC_data$total_PUD_death_Int_dueto_HP5)), sum(as.numeric(LIC_data$total_burden_DALY1_Int_dueto_HP5)), sum(as.numeric(LIC_data$total_DALY1_Int_dueto_HP5))
  ), nrow = 4, byrow = T)
  colnames(world_bank_burden) <- c("total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "20 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "20 age+40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "20、30、40、50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "40 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP",
                                   "40 age+50 age","total_GC_cases","total_GC_death","total_PUD_case","total_PUD_death","total_burden_DALY","total_discount_DALY","total_GC_cases_duetoHP","total_GC_death_duetoHP","total_PUD_case_duetoHP","total_PUD_death_duetoHP","total_burden_DALY_duetoHP","total_discount_DALY_duetoHP"
  )
  rownames(world_bank_burden) <- c("HIC","UMIC","LMIC","LIC")
  
  # Calculate ICER by World Bank income group
  world_bank_ICER <- matrix(c(
    (sum(as.numeric(HIC_data$total_cost1))-sum(as.numeric(HIC_data$total_cost_noInt)))/(sum(as.numeric(HIC_data$total_DALY_noInt))-sum(as.numeric(HIC_data$total_DALY1))), (sum(as.numeric(HIC_data$total_cost2))-sum(as.numeric(HIC_data$total_cost_noInt)))/(sum(as.numeric(HIC_data$total_DALY_noInt))-sum(as.numeric(HIC_data$total_DALY2))), (sum(as.numeric(HIC_data$total_cost3))-sum(as.numeric(HIC_data$total_cost_noInt)))/(sum(as.numeric(HIC_data$total_DALY_noInt))-sum(as.numeric(HIC_data$total_DALY3))),
    (sum(as.numeric(HIC_data$total_cost4))-sum(as.numeric(HIC_data$total_cost_noInt)))/(sum(as.numeric(HIC_data$total_DALY_noInt))-sum(as.numeric(HIC_data$total_DALY4))), (sum(as.numeric(HIC_data$total_cost5))-sum(as.numeric(HIC_data$total_cost_noInt)))/(sum(as.numeric(HIC_data$total_DALY_noInt))-sum(as.numeric(HIC_data$total_DALY5))), 
    (sum(as.numeric(UMIC_data$total_cost1))-sum(as.numeric(UMIC_data$total_cost_noInt)))/(sum(as.numeric(UMIC_data$total_DALY_noInt))-sum(as.numeric(UMIC_data$total_DALY1))), (sum(as.numeric(UMIC_data$total_cost2))-sum(as.numeric(UMIC_data$total_cost_noInt)))/(sum(as.numeric(UMIC_data$total_DALY_noInt))-sum(as.numeric(UMIC_data$total_DALY2))), (sum(as.numeric(UMIC_data$total_cost3))-sum(as.numeric(UMIC_data$total_cost_noInt)))/(sum(as.numeric(UMIC_data$total_DALY_noInt))-sum(as.numeric(UMIC_data$total_DALY3))),
    (sum(as.numeric(UMIC_data$total_cost4))-sum(as.numeric(UMIC_data$total_cost_noInt)))/(sum(as.numeric(UMIC_data$total_DALY_noInt))-sum(as.numeric(UMIC_data$total_DALY4))), (sum(as.numeric(UMIC_data$total_cost5))-sum(as.numeric(UMIC_data$total_cost_noInt)))/(sum(as.numeric(UMIC_data$total_DALY_noInt))-sum(as.numeric(UMIC_data$total_DALY5))), 
    (sum(as.numeric(LMIC_data$total_cost1))-sum(as.numeric(LMIC_data$total_cost_noInt)))/(sum(as.numeric(LMIC_data$total_DALY_noInt))-sum(as.numeric(LMIC_data$total_DALY1))), (sum(as.numeric(LMIC_data$total_cost2))-sum(as.numeric(LMIC_data$total_cost_noInt)))/(sum(as.numeric(LMIC_data$total_DALY_noInt))-sum(as.numeric(LMIC_data$total_DALY2))), (sum(as.numeric(LMIC_data$total_cost3))-sum(as.numeric(LMIC_data$total_cost_noInt)))/(sum(as.numeric(LMIC_data$total_DALY_noInt))-sum(as.numeric(LMIC_data$total_DALY3))),
    (sum(as.numeric(LMIC_data$total_cost4))-sum(as.numeric(LMIC_data$total_cost_noInt)))/(sum(as.numeric(LMIC_data$total_DALY_noInt))-sum(as.numeric(LMIC_data$total_DALY4))), (sum(as.numeric(LMIC_data$total_cost5))-sum(as.numeric(LMIC_data$total_cost_noInt)))/(sum(as.numeric(LMIC_data$total_DALY_noInt))-sum(as.numeric(LMIC_data$total_DALY5))), 
    (sum(as.numeric(LIC_data$total_cost1))-sum(as.numeric(LIC_data$total_cost_noInt)))/(sum(as.numeric(LIC_data$total_DALY_noInt))-sum(as.numeric(LIC_data$total_DALY1))), (sum(as.numeric(LIC_data$total_cost2))-sum(as.numeric(LIC_data$total_cost_noInt)))/(sum(as.numeric(LIC_data$total_DALY_noInt))-sum(as.numeric(LIC_data$total_DALY2))), (sum(as.numeric(LIC_data$total_cost3))-sum(as.numeric(LIC_data$total_cost_noInt)))/(sum(as.numeric(LIC_data$total_DALY_noInt))-sum(as.numeric(LIC_data$total_DALY3))),
    (sum(as.numeric(LIC_data$total_cost4))-sum(as.numeric(LIC_data$total_cost_noInt)))/(sum(as.numeric(LIC_data$total_DALY_noInt))-sum(as.numeric(LIC_data$total_DALY4))), (sum(as.numeric(LIC_data$total_cost5))-sum(as.numeric(LIC_data$total_cost_noInt)))/(sum(as.numeric(LIC_data$total_DALY_noInt))-sum(as.numeric(LIC_data$total_DALY5)))
  ), nrow = 4, byrow = T)
  colnames(world_bank_ICER) <- c("20 age","20 age+40 age","20、30、40、50 age","40 age","40 age+50 age")
  rownames(world_bank_ICER) <- c("HIC","UMIC","LMIC","LIC")
  
  
  
  # Calculate each income group contribution to global burden reduction， at ages 20, 30, 40, and 50
  world_bank_burden_reduction <- matrix(c(
    "20、30、40、50 age",(sum(as.numeric(world_bank_burden[1,1]))-sum(as.numeric(world_bank_burden[1,40])))/(sum(as.numeric(world_bank_burden[,1]))-sum(as.numeric(world_bank_burden[,40]))), (sum(as.numeric(world_bank_burden[1,2]))-sum(as.numeric(world_bank_burden[1,41])))/(sum(as.numeric(world_bank_burden[,2]))-sum(as.numeric(world_bank_burden[,41]))), (sum(as.numeric(world_bank_burden[1,3]))-sum(as.numeric(world_bank_burden[1,42])))/(sum(as.numeric(world_bank_burden[,3]))-sum(as.numeric(world_bank_burden[,42]))), (sum(as.numeric(world_bank_burden[1,4]))-sum(as.numeric(world_bank_burden[1,43])))/(sum(as.numeric(world_bank_burden[,4]))-sum(as.numeric(world_bank_burden[,43]))), (sum(as.numeric(world_bank_burden[1,5]))-sum(as.numeric(world_bank_burden[1,44])))/(sum(as.numeric(world_bank_burden[,5]))-sum(as.numeric(world_bank_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(world_bank_burden[2,1]))-sum(as.numeric(world_bank_burden[2,40])))/(sum(as.numeric(world_bank_burden[,1]))-sum(as.numeric(world_bank_burden[,40]))), (sum(as.numeric(world_bank_burden[2,2]))-sum(as.numeric(world_bank_burden[2,41])))/(sum(as.numeric(world_bank_burden[,2]))-sum(as.numeric(world_bank_burden[,41]))), (sum(as.numeric(world_bank_burden[2,3]))-sum(as.numeric(world_bank_burden[2,42])))/(sum(as.numeric(world_bank_burden[,3]))-sum(as.numeric(world_bank_burden[,42]))), (sum(as.numeric(world_bank_burden[2,4]))-sum(as.numeric(world_bank_burden[2,43])))/(sum(as.numeric(world_bank_burden[,4]))-sum(as.numeric(world_bank_burden[,43]))), (sum(as.numeric(world_bank_burden[2,5]))-sum(as.numeric(world_bank_burden[2,44])))/(sum(as.numeric(world_bank_burden[,5]))-sum(as.numeric(world_bank_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(world_bank_burden[3,1]))-sum(as.numeric(world_bank_burden[3,40])))/(sum(as.numeric(world_bank_burden[,1]))-sum(as.numeric(world_bank_burden[,40]))), (sum(as.numeric(world_bank_burden[3,2]))-sum(as.numeric(world_bank_burden[3,41])))/(sum(as.numeric(world_bank_burden[,2]))-sum(as.numeric(world_bank_burden[,41]))), (sum(as.numeric(world_bank_burden[3,3]))-sum(as.numeric(world_bank_burden[3,42])))/(sum(as.numeric(world_bank_burden[,3]))-sum(as.numeric(world_bank_burden[,42]))), (sum(as.numeric(world_bank_burden[3,4]))-sum(as.numeric(world_bank_burden[3,43])))/(sum(as.numeric(world_bank_burden[,4]))-sum(as.numeric(world_bank_burden[,43]))), (sum(as.numeric(world_bank_burden[3,5]))-sum(as.numeric(world_bank_burden[3,44])))/(sum(as.numeric(world_bank_burden[,5]))-sum(as.numeric(world_bank_burden[,44]))),
    "20、30、40、50 age",(sum(as.numeric(world_bank_burden[4,1]))-sum(as.numeric(world_bank_burden[4,40])))/(sum(as.numeric(world_bank_burden[,1]))-sum(as.numeric(world_bank_burden[,40]))), (sum(as.numeric(world_bank_burden[4,2]))-sum(as.numeric(world_bank_burden[4,41])))/(sum(as.numeric(world_bank_burden[,2]))-sum(as.numeric(world_bank_burden[,41]))), (sum(as.numeric(world_bank_burden[4,3]))-sum(as.numeric(world_bank_burden[4,42])))/(sum(as.numeric(world_bank_burden[,3]))-sum(as.numeric(world_bank_burden[,42]))), (sum(as.numeric(world_bank_burden[4,4]))-sum(as.numeric(world_bank_burden[4,43])))/(sum(as.numeric(world_bank_burden[,4]))-sum(as.numeric(world_bank_burden[,43]))), (sum(as.numeric(world_bank_burden[4,5]))-sum(as.numeric(world_bank_burden[4,44])))/(sum(as.numeric(world_bank_burden[,5]))-sum(as.numeric(world_bank_burden[,44])))
  ), ncol = 6, byrow = TRUE)
  colnames(world_bank_burden_reduction) <- c("20、30、40、50 age","GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(world_bank_burden_reduction) <- c("HIC","UMIC","LMIC","LIC")
  
  # Calculate absolute number of burden cases averted by income group,  at ages 20, 30, 40, and 50
  world_bank_reduce_number <- matrix(c(
    (sum(as.numeric(world_bank_burden[1,1]))-sum(as.numeric(world_bank_burden[1,40]))), (sum(as.numeric(world_bank_burden[1,2]))-sum(as.numeric(world_bank_burden[1,41]))), (sum(as.numeric(world_bank_burden[1,3]))-sum(as.numeric(world_bank_burden[1,42]))), (sum(as.numeric(world_bank_burden[1,4]))-sum(as.numeric(world_bank_burden[1,43]))), (sum(as.numeric(world_bank_burden[1,5]))-sum(as.numeric(world_bank_burden[1,44]))),
    (sum(as.numeric(world_bank_burden[2,1]))-sum(as.numeric(world_bank_burden[2,40]))), (sum(as.numeric(world_bank_burden[2,2]))-sum(as.numeric(world_bank_burden[2,41]))), (sum(as.numeric(world_bank_burden[2,3]))-sum(as.numeric(world_bank_burden[2,42]))), (sum(as.numeric(world_bank_burden[2,4]))-sum(as.numeric(world_bank_burden[2,43]))), (sum(as.numeric(world_bank_burden[2,5]))-sum(as.numeric(world_bank_burden[2,44]))),
    (sum(as.numeric(world_bank_burden[3,1]))-sum(as.numeric(world_bank_burden[3,40]))), (sum(as.numeric(world_bank_burden[3,2]))-sum(as.numeric(world_bank_burden[3,41]))), (sum(as.numeric(world_bank_burden[3,3]))-sum(as.numeric(world_bank_burden[3,42]))), (sum(as.numeric(world_bank_burden[3,4]))-sum(as.numeric(world_bank_burden[3,43]))), (sum(as.numeric(world_bank_burden[3,5]))-sum(as.numeric(world_bank_burden[3,44]))),
    (sum(as.numeric(world_bank_burden[4,1]))-sum(as.numeric(world_bank_burden[4,40]))), (sum(as.numeric(world_bank_burden[4,2]))-sum(as.numeric(world_bank_burden[4,41]))), (sum(as.numeric(world_bank_burden[4,3]))-sum(as.numeric(world_bank_burden[4,42]))), (sum(as.numeric(world_bank_burden[4,4]))-sum(as.numeric(world_bank_burden[4,43]))), (sum(as.numeric(world_bank_burden[4,5]))-sum(as.numeric(world_bank_burden[4,44])))
  ), ncol = 5, byrow = TRUE)
  colnames(world_bank_reduce_number) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(world_bank_reduce_number) <- c("HIC","UMIC","LMIC","LIC")
  
  # Calculate absolute burden averted for single screening at age 40 strategy
  world_bank_reduce_number_40 <- matrix(c(
    (sum(as.numeric(world_bank_burden[1,1]))-sum(as.numeric(world_bank_burden[1,53]))), (sum(as.numeric(world_bank_burden[1,2]))-sum(as.numeric(world_bank_burden[1,54]))), (sum(as.numeric(world_bank_burden[1,3]))-sum(as.numeric(world_bank_burden[1,55]))), (sum(as.numeric(world_bank_burden[1,4]))-sum(as.numeric(world_bank_burden[1,56]))), (sum(as.numeric(world_bank_burden[1,5]))-sum(as.numeric(world_bank_burden[1,57]))),
    (sum(as.numeric(world_bank_burden[2,1]))-sum(as.numeric(world_bank_burden[2,53]))), (sum(as.numeric(world_bank_burden[2,2]))-sum(as.numeric(world_bank_burden[2,54]))), (sum(as.numeric(world_bank_burden[2,3]))-sum(as.numeric(world_bank_burden[2,55]))), (sum(as.numeric(world_bank_burden[2,4]))-sum(as.numeric(world_bank_burden[2,56]))), (sum(as.numeric(world_bank_burden[2,5]))-sum(as.numeric(world_bank_burden[2,57]))),
    (sum(as.numeric(world_bank_burden[3,1]))-sum(as.numeric(world_bank_burden[3,53]))), (sum(as.numeric(world_bank_burden[3,2]))-sum(as.numeric(world_bank_burden[3,54]))), (sum(as.numeric(world_bank_burden[3,3]))-sum(as.numeric(world_bank_burden[3,55]))), (sum(as.numeric(world_bank_burden[3,4]))-sum(as.numeric(world_bank_burden[3,56]))), (sum(as.numeric(world_bank_burden[3,5]))-sum(as.numeric(world_bank_burden[3,57]))),
    (sum(as.numeric(world_bank_burden[4,1]))-sum(as.numeric(world_bank_burden[4,53]))), (sum(as.numeric(world_bank_burden[4,2]))-sum(as.numeric(world_bank_burden[4,54]))), (sum(as.numeric(world_bank_burden[4,3]))-sum(as.numeric(world_bank_burden[4,55]))), (sum(as.numeric(world_bank_burden[4,4]))-sum(as.numeric(world_bank_burden[4,56]))), (sum(as.numeric(world_bank_burden[4,5]))-sum(as.numeric(world_bank_burden[4,57])))
  ), ncol = 5, byrow = TRUE)
  colnames(world_bank_reduce_number_40) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(world_bank_reduce_number_40) <- c("HIC","UMIC","LMIC","LIC") 
  
  # Calculate NNS by World Bank income group
  # For single screening at age 40 strategy
  World_Bank_NNS <- matrix(0, ncol = 5 ,nrow = 4, byrow = TRUE)
  colnames(World_Bank_NNS) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  rownames(World_Bank_NNS) <- c("HIC","UMIC","LMIC","LIC")
  World_Bank_NNS[1,] <- sum(as.numeric(HIC_data$screening_number4))/world_bank_reduce_number_40[1,]
  World_Bank_NNS[2,] <- sum(as.numeric(UMIC_data$screening_number4))/world_bank_reduce_number_40[2,]
  World_Bank_NNS[3,] <- sum(as.numeric(LMIC_data$screening_number4))/world_bank_reduce_number_40[3,]
  World_Bank_NNS[4,] <- sum(as.numeric(LIC_data$screening_number4))/world_bank_reduce_number_40[4,]
  
  
  # Calculate total population aged 20 by World Bank income group
  HIC_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"6" == "High income"])) ; UMIC_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"6" == "Upper middle income"]))
  LMIC_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"6" == "Lower middle income"])) ; LIC_20ages_number <- sum(as.numeric(total_data$"22"[total_data$"6" == "Low income"]))
  
  
  # Compile undiscounted DALYs across WHO regions and income groups
  # Rows: Intervention strategies; Columns: Regions and income groups
  DALYs_WHO_world_bank <- matrix(0, ncol = 10, nrow = 6, byrow = TRUE)
  colnames(DALYs_WHO_world_bank) <- c("AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")
  rownames(DALYs_WHO_world_bank) <- c("No-screening","20age","20+40ages","20,30,40,50ages","40age","40+50ages")
  DALYs_WHO_world_bank[,1:6] <- t(WHO_region_burden[,c(5,18,31,44,57,70)])
  DALYs_WHO_world_bank[,7:10] <- t(world_bank_burden[,c(5,18,31,44,57,70)])
  
  # Compile ICER values across WHO regions and income groups
  # Rows: Intervention strategies; Columns: Regions and income groups
  ICER_WHO_world_bank <- matrix(0, ncol = 10, nrow = 5, byrow = TRUE)
  colnames(ICER_WHO_world_bank) <- c("AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")
  rownames(ICER_WHO_world_bank) <- c("20age","20+40ages","20,30,40,50ages","40age","40+50ages")
  ICER_WHO_world_bank[,1:6] <- t(WHO_region_ICER)
  ICER_WHO_world_bank[,7:10] <- t(world_bank_ICER)
  
  # Calculate per capita discounted cost and DALY burden by income group and strategy
  world_bank_discounted_DALY_cost_HPburden <- matrix(c(sum(as.numeric(HIC_data$total_cost_noInt))/HIC_20ages_number , sum(as.numeric(HIC_data$total_DALY_noInt))/HIC_20ages_number, "20 age", sum(as.numeric(HIC_data$total_cost1))/HIC_20ages_number , sum(as.numeric(HIC_data$total_DALY1))/HIC_20ages_number,
                                                       "20+40 age", sum(as.numeric(HIC_data$total_cost2))/HIC_20ages_number , sum(as.numeric(HIC_data$total_DALY2))/HIC_20ages_number, "20、30、40、50 age", sum(as.numeric(HIC_data$total_cost3))/HIC_20ages_number , sum(as.numeric(HIC_data$total_DALY3))/HIC_20ages_number,
                                                       "40 age",  sum(as.numeric(HIC_data$total_cost4))/HIC_20ages_number , sum(as.numeric(HIC_data$total_DALY4))/HIC_20ages_number, "40+50 age",  sum(as.numeric(HIC_data$total_cost5))/HIC_20ages_number , sum(as.numeric(HIC_data$total_DALY5))/HIC_20ages_number,
                                                       sum(as.numeric(UMIC_data$total_cost_noInt))/UMIC_20ages_number , sum(as.numeric(UMIC_data$total_DALY_noInt))/UMIC_20ages_number, "20 age", sum(as.numeric(UMIC_data$total_cost1))/UMIC_20ages_number , sum(as.numeric(UMIC_data$total_DALY1))/UMIC_20ages_number,
                                                       "20+40 age", sum(as.numeric(UMIC_data$total_cost2))/UMIC_20ages_number , sum(as.numeric(UMIC_data$total_DALY2))/UMIC_20ages_number, "20、30、40、50 age", sum(as.numeric(UMIC_data$total_cost3))/UMIC_20ages_number , sum(as.numeric(UMIC_data$total_DALY3))/UMIC_20ages_number,
                                                       "40 age",  sum(as.numeric(UMIC_data$total_cost4))/UMIC_20ages_number , sum(as.numeric(UMIC_data$total_DALY4))/UMIC_20ages_number, "40+50 age",  sum(as.numeric(UMIC_data$total_cost5))/UMIC_20ages_number , sum(as.numeric(UMIC_data$total_DALY5))/UMIC_20ages_number,
                                                       sum(as.numeric(LMIC_data$total_cost_noInt))/LMIC_20ages_number , sum(as.numeric(LMIC_data$total_DALY_noInt))/LMIC_20ages_number, "20 age", sum(as.numeric(LMIC_data$total_cost1))/LMIC_20ages_number , sum(as.numeric(LMIC_data$total_DALY1))/LMIC_20ages_number,
                                                       "20+40 age", sum(as.numeric(LMIC_data$total_cost2))/LMIC_20ages_number , sum(as.numeric(LMIC_data$total_DALY2))/LMIC_20ages_number, "20、30、40、50 age", sum(as.numeric(LMIC_data$total_cost3))/LMIC_20ages_number , sum(as.numeric(LMIC_data$total_DALY3))/LMIC_20ages_number,
                                                       "40 age",  sum(as.numeric(LMIC_data$total_cost4))/LMIC_20ages_number , sum(as.numeric(LMIC_data$total_DALY4))/LMIC_20ages_number, "40+50 age",  sum(as.numeric(LMIC_data$total_cost5))/LMIC_20ages_number , sum(as.numeric(LMIC_data$total_DALY5))/LMIC_20ages_number,
                                                       sum(as.numeric(LIC_data$total_cost_noInt))/LIC_20ages_number , sum(as.numeric(LIC_data$total_DALY_noInt))/LIC_20ages_number, "20 age", sum(as.numeric(LIC_data$total_cost1))/LIC_20ages_number , sum(as.numeric(LIC_data$total_DALY1))/LIC_20ages_number,
                                                       "20+40 age", sum(as.numeric(LIC_data$total_cost2))/LIC_20ages_number , sum(as.numeric(LIC_data$total_DALY2))/LIC_20ages_number, "20、30、40、50 age", sum(as.numeric(LIC_data$total_cost3))/LIC_20ages_number , sum(as.numeric(LIC_data$total_DALY3))/LIC_20ages_number,
                                                       "40 age",  sum(as.numeric(LIC_data$total_cost4))/LIC_20ages_number , sum(as.numeric(LIC_data$total_DALY4))/LIC_20ages_number, "40+50 age",  sum(as.numeric(LIC_data$total_cost5))/LIC_20ages_number , sum(as.numeric(LIC_data$total_DALY5))/LIC_20ages_number
  ), nrow = 4 ,byrow = T)
  rownames(world_bank_discounted_DALY_cost_HPburden) <- c("High income","Upper middle income","Lower middle income","Low income")
  colnames(world_bank_discounted_DALY_cost_HPburden) <- c("discounted_cost_HP","discounted_DALY_HP","20 age","discounted_cost_HP","discounted_DALY_HP","20+40 age","discounted_cost_HP","discounted_DALY_HP","20、30、40、50 age","discounted_cost_HP","discounted_DALY_HP","40 age","discounted_cost_HP","discounted_DALY_HP","40+50 age","discounted_cost_HP","discounted_DALY_HP")
  
  
  Appendix_7.1_all_cause_GC_and_PUD <- matrix(c(
    WHO_region_burden[1,1], WHO_region_burden[2,1], WHO_region_burden[3,1], WHO_region_burden[4,1], WHO_region_burden[5,1], WHO_region_burden[6,1], world_bank_burden[1,1], world_bank_burden[2,1], world_bank_burden[3,1], world_bank_burden[4,1],
    WHO_region_burden[1,2], WHO_region_burden[2,2], WHO_region_burden[3,2], WHO_region_burden[4,2], WHO_region_burden[5,2], WHO_region_burden[6,2], world_bank_burden[1,2], world_bank_burden[2,2], world_bank_burden[3,2], world_bank_burden[4,2],
    WHO_region_burden[1,3], WHO_region_burden[2,3], WHO_region_burden[3,3], WHO_region_burden[4,3], WHO_region_burden[5,3], WHO_region_burden[6,3], world_bank_burden[1,3], world_bank_burden[2,3], world_bank_burden[3,3], world_bank_burden[4,3],
    WHO_region_burden[1,4], WHO_region_burden[2,4], WHO_region_burden[3,4], WHO_region_burden[4,4], WHO_region_burden[5,4], WHO_region_burden[6,4], world_bank_burden[1,4], world_bank_burden[2,4], world_bank_burden[3,4], world_bank_burden[4,4],
    WHO_region_burden[1,5], WHO_region_burden[2,5], WHO_region_burden[3,5], WHO_region_burden[4,5], WHO_region_burden[5,5], WHO_region_burden[6,5], world_bank_burden[1,5], world_bank_burden[2,5], world_bank_burden[3,5], world_bank_burden[4,5]
  ), nrow = 5, ncol = 10, byrow = T)
  colnames(Appendix_7.1_all_cause_GC_and_PUD) <- c("AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")
  rownames(Appendix_7.1_all_cause_GC_and_PUD) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  
  Appendix_7.2_HP_attributable_GC_and_PUD <- matrix(c(
    total_burden_store[1,7], WHO_region_burden[1,7], WHO_region_burden[2,7], WHO_region_burden[3,7], WHO_region_burden[4,7], WHO_region_burden[5,7], WHO_region_burden[6,7], world_bank_burden[1,7], world_bank_burden[2,7], world_bank_burden[3,7], world_bank_burden[4,7],
    total_burden_store[1,8], WHO_region_burden[1,8], WHO_region_burden[2,8], WHO_region_burden[3,8], WHO_region_burden[4,8], WHO_region_burden[5,8], WHO_region_burden[6,8], world_bank_burden[1,8], world_bank_burden[2,8], world_bank_burden[3,8], world_bank_burden[4,8],
    total_burden_store[1,9], WHO_region_burden[1,9], WHO_region_burden[2,9], WHO_region_burden[3,9], WHO_region_burden[4,9], WHO_region_burden[5,9], WHO_region_burden[6,9], world_bank_burden[1,9], world_bank_burden[2,9], world_bank_burden[3,9], world_bank_burden[4,9],
    total_burden_store[1,10], WHO_region_burden[1,10], WHO_region_burden[2,10], WHO_region_burden[3,10], WHO_region_burden[4,10], WHO_region_burden[5,10], WHO_region_burden[6,10], world_bank_burden[1,10], world_bank_burden[2,10], world_bank_burden[3,10], world_bank_burden[4,10],
    total_burden_store[1,11], WHO_region_burden[1,11], WHO_region_burden[2,11], WHO_region_burden[3,11], WHO_region_burden[4,11], WHO_region_burden[5,11], WHO_region_burden[6,11], world_bank_burden[1,11], world_bank_burden[2,11], world_bank_burden[3,11], world_bank_burden[4,11]
  ), nrow = 5, ncol = 11, byrow = T)
  colnames(Appendix_7.2_HP_attributable_GC_and_PUD) <- c("global","AFR","AMR","EMR","EUR","SEAR","WPR","High income","Upper middle income","Lower middle income","Low income")
  rownames(Appendix_7.2_HP_attributable_GC_and_PUD) <- c("GC cases", "GC death", "PUD incidence", "PUD death" ,"DALY")
  
  # According to the different screening, UBT/SAT, record the result
  if(s == 1){
    Table2_Economic_evaluation_global[1:6,] <- cost_Economic_Evaluation
    Appendix_7.10_global_economic_burden_intervention_cost[1:6,] <- detail_cost_duetoHP_economic
    Table1_Health_impact[1:6,] <- global_burden_case_reduction
    Appendix_7.3_Global_lifetime_disease_burden_averted[1:5,] <- -global_burden_case_number_reduce
    Appendix_7.5_NNS[1:2,] <- global_NNS[c(1,4),]
    differ_screen_WHO_region_discounted_DALY_cost_HPburden[1:6,] <- WHO_region_discounted_DALY_cost_HPburden
    differ_screen_worldbank_region_discounted_DALY_cost_HPburden[1:4,] <- world_bank_discounted_DALY_cost_HPburden
    Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank[1:6,] <- DALYs_WHO_world_bank
    Appendix_7.7_ICER_WHO_and_world_bank[1:5,] <- ICER_WHO_world_bank
    total_WHO_region_burden[1:6,] <- WHO_region_burden
    total_worldbank_region_burden[1:4,] <- world_bank_burden
    total_WHO_NNS[1:6,] <- WHO_NNS
    total_World_Bank_NNS[1:4,] <- World_Bank_NNS
    
    
    Appendix_7.6_NNS_ages40_UBT[,1:6] <- t(WHO_NNS)
    Appendix_7.6_NNS_ages40_UBT[,7:10] <- t(World_Bank_NNS)
    
  }else if(s == 2){
    Table2_Economic_evaluation_global[7:11,] <- cost_Economic_Evaluation[2:6,]
    Appendix_7.10_global_economic_burden_intervention_cost[7:11,] <- detail_cost_duetoHP_economic[2:6,]
    Table1_Health_impact[7:11,] <- global_burden_case_reduction[2:6,]
    Appendix_7.3_Global_lifetime_disease_burden_averted[6:10,] <- -global_burden_case_number_reduce
    Appendix_7.5_NNS[3:4,] <- global_NNS[c(1,4),]
    differ_screen_WHO_region_discounted_DALY_cost_HPburden[7:12,] <- WHO_region_discounted_DALY_cost_HPburden
    differ_screen_worldbank_region_discounted_DALY_cost_HPburden[5:8,] <- world_bank_discounted_DALY_cost_HPburden
    Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank[7:11,] <- DALYs_WHO_world_bank[-1,]
    Appendix_7.7_ICER_WHO_and_world_bank[6:10,] <- ICER_WHO_world_bank
    total_WHO_region_burden[7:12,] <- WHO_region_burden
    total_worldbank_region_burden[5:8,] <- world_bank_burden
    total_WHO_NNS[7:12,] <- WHO_NNS
    total_World_Bank_NNS[5:8,] <- World_Bank_NNS
    
    Appendix_7.11_Country_specific_results[,1] <- total_summary_strategy$country_name
    Appendix_7.11_Country_specific_results[,2] <- total_summary_strategy$burden_GC_HP_nointervation
    Appendix_7.11_Country_specific_results[,3] <- total_summary_strategy$burden_GCdeath_HP_nointervation
    Appendix_7.11_Country_specific_results[,4] <- total_summary_strategy$burden_PUD_HP_nointervation
    Appendix_7.11_Country_specific_results[,5] <- total_summary_strategy$burden_PUDdeath_HP_nointervation
    Appendix_7.11_Country_specific_results[,6] <- total_summary_strategy$burden_HP_DALY_nointervation_undiscounted
    Appendix_7.11_Country_specific_results[,7] <- total_summary_strategy$cost_effectiveness5
    Appendix_7.11_Country_specific_results[,8] <- total_summary_strategy$evaluation5
    Appendix_7.11_Country_specific_results[,9] <- total_summary_strategy$evaluation15
    Appendix_7.11_Country_specific_results[,10] <- total_summary_strategy$evaluation25
    
  }else if(s == 3){
    Table2_Economic_evaluation_global[12:16,] <- cost_Economic_Evaluation[2:6,]
    Appendix_7.10_global_economic_burden_intervention_cost[12:16,] <- detail_cost_duetoHP_economic[2:6,]
    Table1_Health_impact[12:16,] <- global_burden_case_reduction[2:6,]
    Appendix_7.3_Global_lifetime_disease_burden_averted[11:15,] <- -global_burden_case_number_reduce
    Appendix_7.5_NNS[5:6,] <- global_NNS[c(1,4),]
    differ_screen_WHO_region_discounted_DALY_cost_HPburden[13:18,] <- WHO_region_discounted_DALY_cost_HPburden
    differ_screen_worldbank_region_discounted_DALY_cost_HPburden[9:12,] <- world_bank_discounted_DALY_cost_HPburden
    Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank[12:16,] <- DALYs_WHO_world_bank[-1,]
    Appendix_7.7_ICER_WHO_and_world_bank[11:15,] <- ICER_WHO_world_bank
    total_WHO_region_burden[13:18,] <- WHO_region_burden
    total_worldbank_region_burden[9:12,] <- world_bank_burden
    total_WHO_NNS[13:18,] <- WHO_NNS
    total_World_Bank_NNS[9:12,] <- World_Bank_NNS
    
  }else if(s == 4){
    Table2_Economic_evaluation_global[17:21,] <- cost_Economic_Evaluation[2:6,]
    Appendix_7.10_global_economic_burden_intervention_cost[17:21,] <- detail_cost_duetoHP_economic[2:6,]
    Table1_Health_impact[17:21,] <- global_burden_case_reduction[2:6,]
    Appendix_7.3_Global_lifetime_disease_burden_averted[16:20,] <- -global_burden_case_number_reduce
    Appendix_7.5_NNS[7:8,] <- global_NNS[c(1,4),]
    differ_screen_WHO_region_discounted_DALY_cost_HPburden[19:24,] <- WHO_region_discounted_DALY_cost_HPburden
    differ_screen_worldbank_region_discounted_DALY_cost_HPburden[13:16,] <- world_bank_discounted_DALY_cost_HPburden
    Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank[17:21,] <- DALYs_WHO_world_bank[-1,]
    Appendix_7.7_ICER_WHO_and_world_bank[16:20,] <- ICER_WHO_world_bank
    total_WHO_region_burden[19:24,] <- WHO_region_burden
    total_worldbank_region_burden[13:16,] <- world_bank_burden
    total_WHO_NNS[19:24,] <- WHO_NNS
    total_World_Bank_NNS[13:16,] <- World_Bank_NNS
  }
}


# 12 Global Incremental Cost-Effectiveness Analysis#####
# Prepare data
ICEA_data <- as.data.frame(Table2_Economic_evaluation_global)
ICEA_data$Strategy <- rownames(ICEA_data)
ICEA_data <- ICEA_data[, c("Strategy", "Total costs", "Incremental costs", "Incremental DALYs")]
ICEA_data <- ICEA_data[order(ICEA_data$`Incremental DALYs`), ]
rownames(ICEA_data) <- NULL

# Baseline does not participate in dominance assessment
status <- rep("ND", nrow(ICEA_data))
baseline_idx <- which(ICEA_data$Strategy == "No screen")
status[baseline_idx] <- "Baseline"   # Baseline excluded from dominance evaluation

# Double loop to identify strict dominance (D)
daly <- ICEA_data$`Incremental DALYs`
cost <- ICEA_data$`Incremental costs`

for (i in seq_len(nrow(ICEA_data))) {
  if (status[i] == "Baseline") next   # Skip baseline
  for (j in seq_len(nrow(ICEA_data))) {
    if (i == j || status[j] == "Baseline") next   # Skip self and baseline
    if (daly[j] > daly[i] && cost[j] < cost[i]) {
      status[i] <- "D"
      break
    }
  }
}
ICEA_data$Status <- status

# Remove D strategies, then identify extended dominance (ED)
# Keep baseline and all non‑D strategies
frontier <- ICEA_data[ICEA_data$Status != "D", ]
rownames(frontier) <- NULL

repeat {
  n <- nrow(frontier)
  if (n <= 2) break   # At least three strategies needed for extended dominance
  
  # Compute adjacent marginal ICERs
  marg_cost <- diff(frontier$`Incremental costs`)
  marg_daly <- diff(frontier$`Incremental DALYs`)
  icer <- marg_cost / marg_daly   # Length = n-1
  
  # Find first position where ICER decreases: icer[i] > icer[i+1]
  drop_idx <- which(icer[-length(icer)] > icer[-1])[1]
  if (is.na(drop_idx)) break
  
  # The strategy that is extendedly dominated is at row (drop_idx+1) in frontier
  ed_row <- drop_idx + 1
  ed_strategy <- frontier$Strategy[ed_row]
  
  if (ed_strategy != "No screen") {
    ICEA_data$Status[ICEA_data$Strategy == ed_strategy] <- "ED"
  }
  
  # Remove this strategy from the frontier
  frontier <- frontier[-ed_row, ]
  rownames(frontier) <- NULL
}

# Compute marginal ICER for ND strategies
# Extract all ND strategies (final frontier, including baseline)
nd_frontier <- ICEA_data[ICEA_data$Status == "ND" | ICEA_data$Status == "Baseline", ]
nd_frontier <- nd_frontier[order(nd_frontier$`Incremental DALYs`), ]

# Compute marginal cost and marginal effect
marg_cost_nd <- c(0, diff(nd_frontier$`Incremental costs`))
marg_daly_nd <- c(0, diff(nd_frontier$`Incremental DALYs`))
marg_icer_nd <- marg_cost_nd / marg_daly_nd
marg_icer_nd[1] <- NA   # Baseline has no meaningful marginal ICER

# Build lookup table
icer_lookup <- data.frame(Strategy = nd_frontier$Strategy, Marginal_ICER = marg_icer_nd)

# Merge back into original ICEA_data; non‑ND strategies automatically get NA
ICEA_data <- merge(ICEA_data, icer_lookup, by = "Strategy", all.x = TRUE, sort = FALSE)

# Restore order by incremental DALYs
ICEA_data <- ICEA_data[order(ICEA_data$`Incremental DALYs`), ]
rownames(ICEA_data) <- NULL

Appendix_7.8_Incremental_cost_effectiveness_profiles <- ICEA_data[, c("Strategy", "Total costs", "Incremental costs", "Incremental DALYs", "Marginal_ICER", "Status")]



#13 Manuscript Table Generation  #####
# Table 1. Health impact of H. pylori screening and eradication strategies on global lifetime all-cause burden of gastric cancer (GC) and peptic ulcer disease (PUD) in the 2024 20-year-old cohort
print(Table1_Health_impact)
# Table 2. Economic evaluation of global H. pylori screening and eradication strategies in the 2024 20-year-old cohort
print(Table2_Economic_evaluation_global)
# Appendix 7.1 Lifetime disease burden of all-cause GC and PUD in the 2024 cohort of 20-year-olds, by WHO region and World Bank income group
print(Appendix_7.1_all_cause_GC_and_PUD)
# Appendix 7.2 Lifetime disease burden of H. pylori-attributable GC and PUD in the 2024 cohort of 20-year-olds, by WHO region and World Bank income group
print(Appendix_7.2_HP_attributable_GC_and_PUD)
# Appendix 7.3 Global lifetime disease burden of all-cause GC and PUD averted by screening and eradication in the 2024 cohort of 20-year-olds
print(Appendix_7.3_Global_lifetime_disease_burden_averted)
# Appendix 7.4 Health impact of H. pylori screening and eradication on DALYs in the 20-year-old cohort of 2024, by WHO region and World Bank income group
print(Appendix_7.4_health_impact_undiscounted_DALYs_WHO_and_world_bank)
# Appendix 7.5 Global number needed to screen (NNS) to avert a single case, death, and DALY through H. pylori Screening and Eradication in the 2024 cohort of 20-year-olds
print(Appendix_7.5_NNS)
# Appendix 7.6 Number needed to screen (NNS) to avert a single case, death, and DALY though screening (UBT1) and eradication at ages 40, by WHO region and World Bank income group
print(Appendix_7.6_NNS_ages40_UBT)
# Appendix 7.7 Incremental cost-effectiveness ratios for H. pylori screening and eradication, by WHO region and World Bank income group
print(Appendix_7.7_ICER_WHO_and_world_bank)
# Appendix 7.8 Incremental cost-effectiveness profiles, dominance testing and cost-effectiveness frontier of alternative H. pylori screen-and-treat strategies in the 2024 global cohort of 20-year-olds
print(Appendix_7.8_Incremental_cost_effectiveness_profiles)
# Appendix 7.10 Global lifetime economic burden and cost of intervention by H. pylori screening and eradication strategies in the 2024 cohort of 20-year-olds
print(Appendix_7.10_global_economic_burden_intervention_cost)
# Appendix 7.11 Country-specific results for lifetime H. pylori-attributable disease burden and economic evaluation of one-time screening and eradication at the ages of 40 and 50
print(Appendix_7.11_Country_specific_results)

