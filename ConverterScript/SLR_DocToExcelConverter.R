# Dashboard Word to Excel Converter v1.0
# CSU/CEMML - Trevor Lee Even, Ph.D.; Melina Takvorian, melina.takvorian@colostate.edu
# Date: 2026.05.15


# Converts .docx files in input_dir into dashboard-ready xlsx files.
# All headings must match across the document set. Paragraphs must be broken by a double carriage return. 
# Change project_name to an appropriate label for each dataset processed.
# All word documents in the target folder will be converted, so make sure you only have what you want in there.

# This script is specifically for the SLR Air Force and Navy conversions

# Set up ----

## Install / load necessary packages ----

packages <- c("pandoc","xml2","rvest","writexl", "stringr", "readxl", "dplyr")

# Install packages not yet installed
installed_packages <- packages %in% rownames(installed.packages())
if (any(installed_packages == FALSE)) {
  install.packages(packages[!installed_packages])
}

# load packages
invisible(lapply(packages, library, character.only = TRUE))

## Create paths for storing files ----

#####CHANGE AS DIRECTED BELOW --- -- -- -- --- - - -- -- - -  - - - - -  --- - - - - - - --- --- --- -- ---

# ----TEXT FOR YOU TO CHANGE-----------
# Select which installation folder you're working in
input_installation_folder <- "JB Pearl Harbor Hickam"

# Write if working on AF (AIR FORCE) or Navy (NAVY):
inst_sheet = "NAVY"
# inst_sheet = "AIR FORCE"

# If Navy, select which region
navy_region = "Hawaii Region"

# Select which analysis you're doing and the name of the file folder
#PAY ATTENTION TO THE DIRECTION OF THE SLASHES. THEY HAVE TO BE CHANGED TO FORWARD SLASHES, AS SHOWN BELOW
input_SME_folder <- "/SLR/Word to HTML Conversion" 

#the final file name will start with this and will get the date added
subject <- "SLR"
project_name <- paste0(subject, "_", input_installation_folder)

# this will select which base to select your data from
ifelse(inst_sheet == "AIR FORCE",
       input_umbrella <- "N:/RStor/CEMML/ClimateChange/1_USAFClimate/1_USAF_Natural_Resources/20_2_0004_RevisitingPhase1/",
       input_umbrella <- paste0("N:/RStor/CEMML/ClimateChange/2_NavyClimate/Round2_Extremes_INRMP_integ/", navy_region, "/"))

#####NO MORE CHANGES --- -- -- -- --- - - -- -- - -  - - - - -  --- - - - - - - --- --- --- -- ---

  input_dir <-  paste0(input_umbrella, input_installation_folder, input_SME_folder)
  current_date <- format(Sys.Date(), "%Y%m%d")  # e.g., "2025-09-24"

#ERROR CATCH: open files ----
  
  filenames <- list.files(input_dir) #create list of files in the folder
  openfiles <- list()
  
  for(file in 1:length(filenames)){ #check that there are no open files
    if(startsWith(filenames[file], "~")){
      openfiles[length(openfiles)+1] <- filenames[file]
    }else next
  } 
  
  if(!length(openfiles)==0){
    stop("The following document(s) is open on a computer. This script cannot run unless all files are closed.\n 
           Open files are listed below: \n", openfiles)
  }
  
# ----- * Word->HTML function ----
# takes Word document (input) and turns it into HTML file (output)

convert_docx_to_html_full <- function(docx_file) {
  html_file <- tempfile(fileext = ".html")
  
  pandoc::pandoc_convert(
    file = docx_file,
    output = html_file,
    from = "docx",
    to = "html",
    standalone = TRUE, 
    args =  c("--wrap=none")
  )
  
  xml2::read_html(html_file)
}



# ----- * HTML->pieces function ----
# reads HTML file (input) and separate sections for building table later 
parse_html_sections <- function(html_doc) {
  headings <- rvest::html_nodes(html_doc, "h1") #identify headings
  sections <- vector("list", length(headings)) #create list of headings (sections)
  
  for (i in seq_along(headings)) { #for each section, concatenate all the info that belongs to it (across docs)
    start_node <- headings[[i]]
    
    end_node <- if (i < length(headings)) headings[[i + 1]] else NULL
    siblings <- xml2::xml_find_all(start_node, "following-sibling::*")
    if (!is.null(end_node)) {
      idx <- which(vapply(siblings, identical, logical(1), y = end_node))
      if (length(idx) == 0) idx <- length(siblings) + 1
      siblings <- siblings[seq_len(idx - 1)]
    }
    
    
    # Insert a space between concatenated HTML nodes
    content_html <- paste(as.character(siblings), collapse = " ")
    sections[[i]] <- list(title = xml_text(start_node), content = content_html)
  }
  
  names(sections) <- vapply(sections, `[[`, "", "title")
  lapply(sections, `[[`, "content")
}

# ----- * removing spaces after headings function -----
#if results[i] ends with " ", remove it
remove_end_blanks <- function(result_list){
  
  for(i in 1:length(result_list)){
    templist <- result_list[[i]]
    
    for(heading in 1:length(templist)){
      if(endsWith(names(templist)[heading], " ")){
        
        headingWithSpace <- names(templist)[heading] #save heading to local object
        print(headingWithSpace)
        
        endstring <- stringr::str_length(headingWithSpace) #find length of heading's string
        
        endstring <- as.numeric(endstring)-1
        
        headingNoSpace <- substr(headingWithSpace, 1, endstring) #remove space from end and save
        #print(headingNoSpace)
        
        names(result_list[[i]])[heading] <- headingNoSpace
        print(names(result_list[[i]][heading]))
      }else next
    }
  }
  return(result_list)
}
  
# ----- * remove '\r\n' from heading names -----
  #if results[i] includes '\r\n', remove it
  remove_accidental_return <- function(result_list){
    
    for(i in 1:length(result_list)){
      templist <- result_list[[i]]
      
      for(heading in 1:length(templist)){
        if(stringr::str_detect(names(templist)[heading], "\\r\\n")){
          
          #replace "\r\n" with nothing
          headingWithProblem <- names(templist)[heading] #save heading to local object
          
          newHeading <- stringr::str_replace_all(headingWithProblem, "\\r\\n", " ")
          
          names(result_list[[i]])[heading] <- newHeading
          print(names(result_list[[i]][heading]))
        }else next
      }
    }
    return(result_list)
  }


  # ----- * replace the last instance of a substring -----
  replace_all_except_last <- function(s, from, to) {
    # Find the last occurrence of `from`
    matches <- gregexpr(from, s, fixed = TRUE)[[1]]
    
    # No occurrences — return as-is
    if (matches[1] == -1){return(s)}
    
    last_pos <- tail(matches, 1)
    last_len <- attr(matches, "match.length") |> tail(1)
    
    # Split into before and after (inclusive of) the last match
    before <- substr(s, 1, last_pos - 1)
    after  <- substr(s, last_pos, nchar(s))
    
    # Replace all occurrences in the prefix, leave the tail unchanged
    paste0(gsub(from, to, before, fixed = TRUE), after)
  }
  
  # * remove paragraph notation ----
  p_be_gone <-  function(df, columns){
    for(col in columns){
      if (!col %in% colnames(df)) {
        warning(paste("Column not found, skipping:", col))
        next
      }
      #remove paragraph notation
      df[[col]] <- stringr::str_replace_all(df[[col]], "<p>", '')
      df[[col]] <- stringr::str_replace_all(df[[col]], "</p>", '')
      
    }
    return(df)
  }
  
# RUN ----
docx_files <- list.files(input_dir, pattern = "\\.docx$", full.names = TRUE) #pull list of all files in folder
docx_files <- docx_files[!grepl("^~\\$", basename(docx_files))]

results <- list()

for (file in docx_files) { #for each file, convert it to HTML, Identify its sections, delete empty headers, add to a results mega-list
  html_doc <- convert_docx_to_html_full(file)
  sections <- parse_html_sections(html_doc)
  sections <- sections[names(sections) != ""] #remove accidental headers
  results[[basename(file)]] <- sections
}

#QAQC heading names for trailing spaces and line breaks
results <- remove_end_blanks(results)
results <- remove_accidental_return(results)

#unfold the results list to be able to create a dataframe
all_headings <- unique(unlist(lapply(results, names)))


# Create dataframe and input HTML in proper sections ----
  df <- data.frame(matrix(NA_character_, length(results), length(all_headings)),
                   stringsAsFactors = FALSE)
  colnames(df) <- all_headings
  rownames(df) <- names(results)
  for (i in seq_along(results)) {
    for (col in names(results[[i]])) {
      df[i, col] <- results[[i]][[col]]
    }
  }
  
  # Make sure SITEID column is filled, and get rid of InstallationName column for now
  if("SITENAME" %in% all_headings) {
    df <- df %>% 
      mutate(SITEID = first(SITEID)) %>% 
      select(-SITENAME)
  }
  
##remove paragraph notation where desired (MA moved this from below to get SITENAME code to work ----
  cols_to_change <- c("SITEID") #change this to the name of the columns in the specific analysis
  df <- p_be_gone(df, cols_to_change)
  
## add full SITENAME, SITEID ----
  if(inst_sheet == "NAVY"){
    for(i in 1:nrow(df)){
      installation_info <- readxl::read_xlsx("Installation_IDs.xlsx", sheet=2)
      SITENAME <- installation_info$InstallationNames[installation_info$SITEID == df$SITEID[i]]
      df[i,"InstallationNames"] <- SITENAME
      df <- df %>% relocate(InstallationNames, .after = SITEID)
    }
  }else if(inst_sheet == "AIR FORCE"){
    for(i in 1:nrow(df)){
      installation_info <- readxl::read_xlsx("Installation_IDs.xlsx", sheet=1)
      SITENAME <- installation_info$SITENAME[installation_info$SITEID == df$SITEID[i]]
      df[i,"SITENAME"] <- SITENAME
      df <- df %>% relocate(SITENAME, .after = SITEID)
    }
  }

##references hanging indent ----
#add REFERENCES SECTION HANGING INDENT <p style=padding-left:15px;text-indent:-15px;> 
for(i in 1:nrow(df)){
  df$References[i]
  #replace each <p> to <p style=padding-left:15px;text-indent:-15px;>
  temp_string <- df$References[i]
  temp_string1 <- stringr::str_replace_all(temp_string, "<p>", '<p style=padding-left:15px;text-indent:-15px;>')
  #temp_string2 <- replace_all_except_last(temp_string1, "</p>", "</p> <br>")
  df$References[i] <- temp_string1 #change to temp_string2 if you are adding the line breaks
}
  
##line breaks [manually input columns] ----

numbblocks <- c(5,7) # Change to the columns that need line breaks between paragraphs
    #add blank line after each paragraph
    for(a in 1:length(numbblocks)){
      col_num <- numbblocks[[a]]
      for(b in 1:nrow(df)){
        if(is.na(df[[col_num]][b])) next

        #replace each </p> to </p> <br>
        temp_string <- df[[col_num]][b]
        temp_string1 <- replace_all_except_last(temp_string, "</p>", "</p> <br>")
        df[[col_num]][b] <- temp_string1
      }
    }
 
  
# Things to do for Navy:
  # Remove ObjectID column
  # Reorder SITEID to after InstallationNames
  # New column called ScenarioID that has an ordered list (1-12), case_when?
  # Don't need the last 8 columns
  
  
  if(inst_sheet == "NAVY"){
    # choose columns to remove. This selects the first (ObjectID) and last 8 (metadata for AGOL)
    
    # Writing new code to only remove ObjectID if it's in the headers list
    if("ObjectID" %in% all_headings){
      cols_to_remove <- c(1, (ncol(df)-7):ncol(df))
    } else {
      cols_to_remove <- (ncol(df)-7):ncol(df)
    }
    
    # get rid of unnecessary <p> notation to help with ScenarioID encoding
    # If you run into an error here, it may be because it's called "Navy_Scenario"
    # writing code to change that so the rest works:
    if("Navy_Scenario" %in% all_headings){
      df <- df %>% rename(Scenario = Navy_Scenario)
    }
    
    
    df2 <- p_be_gone(df, c("Scenario", "AnnualChanceEvent"))
    
    # put it all together, encode ScenarioID
    df_navy <- df2 %>% 
      select(-all_of(cols_to_remove)) %>%  # remove unnecessary columns
      mutate(ScenarioID = case_when(
        Scenario == "Moderate/Near Term" & AnnualChanceEvent == "None" ~ 1,
        Scenario == "Moderate/Near Term" & str_detect(AnnualChanceEvent, "5") ~ 2, # if these don't work, may need to add ACE to them
        Scenario == "Moderate/Near Term" & str_detect(AnnualChanceEvent, "1") ~ 3,
        Scenario == "Moderate/Far Term" & AnnualChanceEvent == "None" ~ 4,
        Scenario == "Moderate/Far Term" & str_detect(AnnualChanceEvent, "5") ~ 5,
        Scenario == "Moderate/Far Term" & str_detect(AnnualChanceEvent, "1") ~ 6,
        Scenario == "High/Near Term" & AnnualChanceEvent == "None" ~ 7,
        Scenario == "High/Near Term" & str_detect(AnnualChanceEvent, "5") ~ 8,
        Scenario == "High/Near Term" & str_detect(AnnualChanceEvent, "1") ~ 9,
        Scenario == "High/Far Term" & AnnualChanceEvent == "None" ~ 10,
        Scenario == "High/Far Term" & str_detect(AnnualChanceEvent, "5") ~ 11,
        Scenario == "High/Far Term" & str_detect(AnnualChanceEvent, "1") ~ 12)) %>% 
      relocate(SITEID, .after = InstallationNames) %>% 
      relocate(ScenarioID, .after = Scenario) %>% 
      arrange(ScenarioID)
  }
  

# Export final files ----
  
  # Figure out what output to use (AF vs NAVY) ############# MA ADDED THIS TO MAKE SURE THE RIGHT OUTPUT COMES OUT, 
    #...ALSO FILENAME HAS CHANGED TO REFLECT THIS
  if (inst_sheet == "NAVY") {
    output_file <- df_navy
  } else {
    output_file <- df
  }
  
  
  ##export excel to 3ViewerPackages folder ----
    out_dir <- paste0(input_umbrella, input_installation_folder, "/3ViewerPackages/HTML_excels") 
    # ******** NOTE THAT THE FOLDER STRUCTURE MUST MATCH WHAT IS ABOVE ^^^ EXACTLY.  **********
    # CHANGE out_dir AS NEEDED IF THERE ARE ANY DIFFERENCES IN THE LOCATION YOU WANT TO SAVE TO.
    
    if (!dir.exists(out_dir)) dir.create(out_dir, recursive = TRUE)
    
   output_filename <- paste0(project_name, "_HTML_formatted_", current_date, ".xlsx")
   write_xlsx(output_file, file.path(out_dir, output_filename)) #create file and save to 3ViewerPackages folder
   message("Conversion complete. XLSX saved to: ", file.path(out_dir, output_filename))
  
  ##create shortcut to Word to HTML folder ----
    out_full_path <- file.path(out_dir, output_filename) #save the path to the excel in 3ViewerPackages
    output_filelink <- paste0(project_name, "_HTML_formatted_", current_date, ".lnk") #create shortcut name
    shortcut_location <- file.path(input_dir, output_filelink) #save the path to the future shortcut
  
    shell(paste0( #create shortcut to Word to HTML Conversion folder (this uses the Windows power shell)
      'powershell -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; ',
      '$s = $ws.CreateShortcut(\'', shortcut_location, '\'); ',
      '$s.TargetPath = \'', out_full_path, '\'; ',
      '$s.Save()"'
    )) 


# clean environment, so that things can run properly for the next run  
  #rm(list = ls()) 

