# import data from MSI-data and write to CSVs

library(dplyr)
library(readxl)

## Set years to include in annual MSI report
min.year = 2020
max.year = 2024

## set relative path for reading in data files
path.dat <- "../../MSI-data/data/"

## read in data
data <- read_excel(paste0(path.dat, "HCMSI_Records_SWFSC_Main.xlsx"))

## set variable types
data <- data %>% 
  mutate(SWFSC.Record.ID = as.character(SWFSC.Record.ID))

## write CSVs in MSI-report/data directory  ########### NOTE "temp_" IN FILENAMES TO AVOID OVERWRITING PUBLISHED DATA when testing code updates. Ideally do not run at all except on a dev branch.#####
### for all data through year being reported
write.csv(data %>% filter(Year <= max.year) %>% select(-DateAdded, -(Lat.Dec:Notes)), 
          "../data/temp_HCMSI_Records_SWFSC_2007_LatestPublishedYear.csv", 
          row.names=F, fileEncoding="UTF-8")
### for five years covered by report
write.csv(data %>% filter(Year %in% min.year:max.year) %>% select(-DateAdded, -(Lat.Dec:Notes)), 
          paste0("../data/temp_", min.year, "_", max.year, "_5yr_MSI.csv"),                        
          row.names=F, fileEncoding="UTF-8")

rm(list=ls())
