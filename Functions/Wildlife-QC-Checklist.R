## Wildlife QC File
# CSU/CEMML - Melina Takvorian, melina.takvorian@colostate.edu
# Date: 2026.12.30


# This file is to be used to QC the files that were just Converted and put into a dataframe.
# The intent of this file is to expedite addressing errors that originate in the WORD files. 

# SET UP -----
packages <- c("stringr", "dplyr", "useful")

# Install packages not yet installed
installed_packages <- packages %in% rownames(installed.packages())
if (any(installed_packages == FALSE)) {
  install.packages(packages[!installed_packages])
}

# load packages
invisible(lapply(packages, library, character.only = TRUE))

# BEFORE MANIPULATING TEXT OR COLUMNS: -----

## SITEIDs ----
  ## Are they all the same? If they are different, was that on purpose?
    unique_sites <- unique(df$SITEID)
    if(length(unique_sites) > 1){
      cat("NOTICE:\n",
        "  MULTIPLE SITENAMES: ", unique_sites, "\n",
        "  There are multiple SITEIDs within this one run. Confirm that this is correct, or edit the Word file and re-run. \n")
    }

## STATUS ----
  ## TEVA only
  ## Are there any missing Federal, State or OtherStatus entries?
    status_blanks <- 0
    
    for(i in 1:nrow(df)){
      statuses_row <- c(df$FedTxt[i], df$StateTxt[i], df$AdditionalStatus[i])
      
      for(status in 1:length(statuses_row)){
        
        if(statuses_row[status] == "" | is.na(statuses_row[status])){
          status_blanks <- status_blanks + 1
        }
        return(status_blanks)
      }
    }
    
    if(status_blanks != 0){
      cat("MISSING PROTECTIONS STATUS: \n", "There are _", status_blanks, "_ rows with blank statuses in this run. \n")
    }


## Installation Presence -----
  ## TEVA only
  ## Are there any "Confirmed on the Installation" that have NO BreedingPresence? Are there any "Potential to Exist" that have a BreedingPresence?
    for(i in 1:nrow(df)){
      if(any(df$Presence[i] == "Confirmed on the installation") && df$BreedingStatus[i] == ""){
        cat("MISSING BREEDING STATUS: \n Species: ", df$CommonName[i], " in row", i, 
            "is Confirmed on the installation, but missing a breeding status. \n")
      }
      else if(df$Presence[i] == "Potential to exist on the installation" && df$BreedingStatus[i] != ""){
        cat("WRONG BREEDING STATUS: \n Species: ",  df$CommonName[i], "row: ", i,  " does not ocur, but has a breeding status. \n")
      }
      else if(df$Presence[i] == ""){
        cat("MISSING PRESENCE ON INSTALLATION. \n Species: ", 
            df$CommonName[i], "row: ", i, "is missing 'Confirmed' or 'Potential to exist'. \n ")
      }
    }


## Habitats ----
  ## Are there any blanks in the FirstHabitat column?
    for(i in 1:nrow(df)){
        if(df$FirstHabitat[i] == "" | is.na(df$FirstHabitat[i])){
          cat("There is at least one row of this dataset that is missing a FirstHabitat. Correct this and re-run the Converter.")
        }
    }

  ## Do these names match the Icons names EXACTLY?
    SVG_path <- "N:/RStor/CEMML/ClimateChange/0_Natural Resources Teams/GIS/SVGIcons"
    SVG_list <- list.files(path = SVG_path, pattern = "\\.png$")
    
    SVG_Icons <- gsub("_", " ", SVG_list)
    
    #remove .shp ending to be able to run comparison later
    for(i in 1:length(SVG_Icons)){
      strL <- str_length(SVG_Icons[i])
      newL <- strL - 4
      SVG_Icons[i] <- str_sub(SVG_Icons[i],1,newL)
    }
    
    habitat_names <- unique(c(df$FirstHabitat, df$SecondHabitat, df$ThirdHabitat, df$FourthHabitat))
    
    for(i in 1:nrow(df)){
      row_check <- df[i, c(10:13)] #need to select for the habitat columns only
      for(a in 1:4){
        if(!row_check[[a]] %in% SVG_Icons && row_check[[a]] != ""){
          hab_name <- row_check[[a]]
          cat("HABITATS MISSPELLED: \n Species: ",  df$CommonName[i], "row: ", i,  " habitat number: ", a, "/ habitat: '",
              hab_name, "' does not match any Habitat Icon. \n", 
              "To check what acceptable names are, print the SVG_Icons object. (it is alphabetically sorted already) \n")
          }
      }
    }
  
    
## Vulnerability Score ----
  ## Is this in all caps?
    
    case_result <- find.case(df$VulnerabilityResult, case = "upper")
    
    if(all(case_result != TRUE)){
      cat("Some vulnerability scores in this run are not properly capitalized. They should be ALL CAPS. Correct and re-run.")
    }
  
## Confidence ----
  ## Is this in PascalCase?

    case_result <- find.case(df$Confidence, case = "mixed")
    
    if(all(case_result != TRUE)){
      cat("Some Confidence scores in this run are not properly capitalized. They should be Pascal Case. Correct and re-run.")
    }

## NE_Text ----
  ## Are there double-headings?
    for(i in 1:nrow(df)){
      if("NE" %in% df$NE_Text[i]){
        cat("Species: ", df$CommonName, "row: ", i, " has an unecessary heading within the text. Remove this and re-run.")
      }
    }
    
  ## Are there any periods at the end of the lists?

    
    
## OE_Text ----
  ## Are there double-headings?
  
  ## Are there any periods at the end of the lists?

## AC_Text ----
  ## Are there double-headings?
  
  ## Are there any missing periods at the end of the bullet points?

## AC_Level ----
  ## Are there any 'error, invalid input's?



## S_Text ----
  ## Are there double-headings?

  ## Are there any missing periods at the end of the bullet points?
  
  
# AFTER ADDITIONS: ----
  
  ## VulnColor -----
    ## not sure what to do here
    if(any(df$VulnColor == "error, invalid input")){
      cat("There is a typo in the VulnerabilityResult column that has created an invalid input in the VulnColor column. \n
          Check to make sure that the capitalization and spelling is correct in the VulnerabilityResult column. \n
          Valid entries include: 'VERY HIGH, HIGH, MODERATE, LOW' ")
    }
  
  ## VulnNum -----
    ## Is there a hex code assigned to the vulnerability score?
    if(any(df$VulnNum == 999)){
      cat("There is a typo in the VulnerabilityResult column that has created an invalid input in the VulnNum column. \n
          Check to make sure that the capitalization and spelling is correct in the VulnerabilityResult column. \n
          Valid entries include: 'VERY HIGH, HIGH, MODERATE, LOW' ")
    }
  
  ## Confidence Number ----
    ## Are there any 'error, invalid input's?
    if(any(df$ConfNum == 999)){
      cat("There is a typo in the Confidence column that has created an invalid input in the ConfNum column. \n
          Check to make sure that the capitalization and spelling is correct in the Confidence column. \n
          Valid entries include: 'High, Moderate, Low'")
    }
  
  ## VulnSummary -----
    ## Is there a hex code assigned to the vulnerability score within the text?
  
    ## Is there a line break for a summary with multiple paragraphs?
  
  ## NE_Text ----
    ## Are glossary terms bolded?
  
  ## NE_Level ----
    ## Are there any 'error, invalid input's?
  
  ## OE_Text ----
    ## Are glossary terms bolded?
  
  ## OE_Level ----
    ## Are there any 'error, invalid input's?
  
  ## AC_Text ----
    ## Are glossary terms bolded?
  
  ## S_Text ----
    ## Are glossary terms bolded?
  
  ## S_Level ----
    ## Are there any 'error, invalid input's?
  
  ## References ----
    ## Are there hanging indents?
  
    ## Is United States punctuated correctly (depends between AF and Navy)?
  
  ## Overall ----
    ## Outside of the References section, are there instances of '&amp;', '&gt', or '&lt;'?
  
    ## Are all citations superscripted and at the end of the sentence?
  
    ## Is the same term getting bolded more than once in the same row/assessment?

