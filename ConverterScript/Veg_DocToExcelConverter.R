# Dashboard Word to Excel Converter v1.0
# CSU/CEMML - Trevor Lee Even, Ph.D.; Melina Takvorian, melina.takvorian@colostate.edu
# Date: 2025.11.14


# Converts .docx files in input_dir into dashboard-ready xlsx files.
# All headings must match across the document set. Paragraphs must be broken by a double carriage return. 
# Change project_name to an appropriate label for each dataset processed.
# All word documents in the target folder will be converted, so make sure you only have what you want in there.

# Set up ----

## Install / load necessary packages ----

  packages <- c("pandoc","xml2","rvest","writexl", "readxl", "tidyverse")
  
  # Install packages not yet installed
  installed_packages <- packages %in% rownames(installed.packages())
  if (any(installed_packages == FALSE)) {
    install.packages(packages[!installed_packages]) #error here
  }
  
  # load packages
  invisible(lapply(packages, library, character.only = TRUE))

## Create paths for storing files ----

#####CHANGE AS DIRECTED BELOW --- -- -- -- --- - - -- -- - -  - - - - -  --- - - - - - - --- --- --- -- ---

  #PAY ATTENTION TO THE DIRECTION OF THE SLASHES. THEY HAVE TO BE CHANGED TO FORWARD SLASHES, AS SHOWN BELOW
    #the broad folder structure
    #AIR FORCE  
    input_umbrella <- "N:/RStor/CEMML/ClimateChange/1_USAFClimate/1_USAF_Natural_Resources/20_2_0004_RevisitingPhase1/"
    
    #NAVY
    # input_umbrella <- "N:/RStor/CEMML/ClimateChange/2_NavyClimate/Round2_Extremes_INRMP_integ/MidLant Region/"
    
    #the specific folder inside the Document to HTML Table Converter where the input files are
    input_installation_folder <- "Fort Yukon LRRS" #corresponds to shortName on the installation_info.xlsx
    input_SME_folder <- "/Vegetation_Habitats/Word to HTML Conversion"
    
    # Select this if the installation is qualitative (no veg groups or 1 row stating there are no veg groups)
    # IF IT IS qualitative, some of the code to create the df_veg file won't work
    #   That is ok! We technically only use the df_bio dataframe to create our output veg file
    qualitative <- FALSE
    
    #the final file name will start with this and will get the date added
    subject <- "Veg"
    project_name <- paste0(subject, "_", input_installation_folder) 
    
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
  convert_docx_to_html_full <- function(docx_file, filepath) {
    #html_file <- tempfile(fileext = ".html")
    html_file <- paste0(filepath, "/output1.html")
    
    pandoc::pandoc_convert(
      file = docx_file,
      output = html_file,
      from = "docx",
      to = "html",
      standalone = TRUE,
      args = c("--wrap=none")
    )
    
    xml2::read_html(html_file)
  }


# ----- * HTML->pieces function ----
#reads HTML file (input) and separate sections for building table later
  parse_html_sections_bio <- function(html_doc, section_indices) {
    #identify all headings
    headings <- rvest::html_nodes(html_doc, "h1") #identify headings
    sections <- vector("list", length(section_indices)) #create list of headings (sections)
    
    for (i in seq_along(section_indices)) { # Iterate over specified sections
        print(paste("Parsing section:", section_indices[i]))
        
      start_node <- headings[[section_indices[i]]]
      
      #end_node <- if (i < length(section_indices)) headings[[section_indices[i + 1]]] else NULL
      end_node <- if (i < length(section_indices)) headings[[i + 1]] else NULL
        #print(headings[section_indices[i + 1]])

      siblings <- xml2::xml_find_all(start_node, "following-sibling::*")
      if (!is.null(end_node)) {
        idx <- which(vapply(siblings, identical, logical(1), y = end_node))
        if (length(idx) == 0) idx <- length(siblings) + 1
        siblings <- siblings[seq_len(idx - 1)]
      }
      
      # Insert a space between concatenated HTML nodes
      content_html <- paste(as.character(siblings), collapse = " ")
      sections[[i]] <- content_html
        #print(content_html)
    }
    
    # Assign section titles as names to the list elements
    names(sections) <- sapply(headings[section_indices], xml_text)
    sections
    
  }
  
  
  parse_html_sections_veg <- function(html_doc, section_indices) {
    #identify all headings
    headings <- rvest::html_nodes(html_doc, "h1") #identify headings
    sections <- vector("list", length(section_indices)) #create list of headings (sections)
    
    for (i in seq_along(section_indices)) { # Iterate over specified sections
      print(paste("Parsing section:", section_indices[i]))
      
      start_node <- headings[[section_indices[i]]]
      
      end_node <- if (i < length(section_indices)) headings[[section_indices[i + 1]]] else NULL
      #end_node <- if (i < length(section_indices)) headings[[i + 1]] else NULL
        #print(headings[section_indices[i + 1]])
      
      siblings <- xml2::xml_find_all(start_node, "following-sibling::*") #finds all instances of the heading in the document
      if (!is.null(end_node)) { 
        idx <- which(vapply(siblings, identical, logical(1), y = end_node)) #
        if (length(idx) == 0) idx <- length(siblings) + 1
        siblings <- siblings[seq_len(idx - 1)]
      }
      
      # Insert a space between concatenated HTML nodes
      content_html <- paste(as.character(siblings), collapse = " ")
      sections[[i]] <- content_html
      #print(content_html)
    }
    
    # Assign section titles as names to the list elements
    names(sections) <- sapply(headings[section_indices], xml_text)
    sections 
    
  }
# ----- * removing spaces after headings function -----
#if sections[i] ends with " ", remove it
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

# ----- * remove paragraph notation -----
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
  
# RUN ----
  
  #initialize objects for storing file info
  docx_files <- list.files(input_dir, pattern = "\\.docx$", full.names = TRUE) #pull list of all files in folder
  results_bio <- list()
  results_veg <- list()
  
  #for each file, convert it to HTML, Identify its sections, delete empty headers, add to a results mega-list
    for (file in docx_files) { 
      html_doc <- convert_docx_to_html_full(file, input_dir)
      
      #identify all headings
      headings <- rvest::html_nodes(html_doc, "h1")
      
      #create a list of all heading names
      nlist <- c()
      for(i in seq_along(headings)){
        temp <- xml_attr(headings[[i]], "id")
        nlist[length(nlist)+1] <- temp
      }
      
      last <- as.numeric(length(nlist))
      
      # Define indices for bioclimatic and vegetation sections
      bio_indices <- c(1:3, last) # Bioclimatic sections
      veg_indices <- c(1:3, 4:(last - 1)) # Vegetation sections
      
      
      #Create BIO table list
      sections_bio <- parse_html_sections_bio(html_doc, bio_indices)
      sections_bio <- sections_bio[names(sections_bio) != ""] #remove accidental headers
      results_bio[[basename(file)]] <- sections_bio #should be a list of headings and its text
      
      #Create VEG table listkjo
      sections_veg <- parse_html_sections_veg(html_doc, veg_indices)
      sections_veg <- sections_veg[names(sections_veg) != ""] #remove accidental headers
      results_veg[[basename(file)]] <- sections_veg #should be a list of headings and its text
    }

#remove blank spaces after headings that could cause additional headers accidentally
  results_bio <- remove_end_blanks(results_bio)
  results_veg <- remove_end_blanks(results_veg)
  results_veg <- remove_accidental_return(results_veg)


#unfold the results list to be able to create a dataframe
  all_headings_bio <- unique(unlist(lapply(results_bio, names)))
  all_headings_veg <- unique(unlist(lapply(results_veg, names)))

# Create dataframe and input HTML in proper sections ----
  
  ##BIO----
    df_bio <- data.frame(matrix(NA_character_, length(results_bio), length(all_headings_bio)),
                         stringsAsFactors = FALSE)
    colnames(df_bio) <- all_headings_bio
    rownames(df_bio) <- names(results_bio)
    
    for (i in seq_along(results_bio)) {
      for (col in all_headings_bio) {
        if (col %in% names(results_bio[[i]])) {
          df_bio[i, col] <- results_bio[[i]][[col]]
        }else{df_bio[i, col] <- NA} #ChatGPT help
      }
    }

  ##VEG----

    #find the indices within the list that are new occurrences of 'Vegetation Group Name'
      num_files <- as.list(c(1:as.numeric(length(results_veg)))) #initialize list
      
      #create mini lists for each instance of new veg group
        for(file in seq_along(results_veg)){
          veg_names <- names(results_veg[[file]]) #create list of headings from each file
          indices <- c()
          
          for(i in seq_along(veg_names)){ 
            if(veg_names[i] =="New_Vegetation_Group"){  #if the heading at this index is a new veg group
              indices[length(indices)+1] <- i} #save the index to the end of the indices list
          }
          num_files[[file]] <- indices #append the indices of new veg group to this number file in the folder
        }

    #use the indices to create smaller lists as keys to sections of Veg Groups in the document
      #initialize objects
      total_rows <- 0
      split_sections <- vector("list", length(results_veg))
  
      #create mini lists, assign data to them
      for(file in seq_along(results_veg)){ #for each heading
        
        for(i in seq_along(num_files[[file]])){ #in each file
          finish <- i+1 
          
          if(finish <= length(num_files[[file]])){ #if we aren't past the last file in the folder,
            secondtolast <- num_files[[file]][[finish]] #get the instance of the next New Veg heading
            secondtolast <- secondtolast-1 #we want to stop BEFORE we get to the next section
            
            num_pair <- c(num_files[[file]][[i]]:secondtolast) #create range from one to the next
            
            total_rows <- total_rows + length(num_pair) #sum all iterations to see how long the df should be
            
            split_sections[[file]][[length(split_sections[[file]])+1]] <- num_pair #create a nested list with each index within a veg group section
            
          }else{ #case for the last instance of new veg group
            num_pair <- c(num_files[[file]][[i]]:(length(results_veg[[file]])-1))
            total_rows <- total_rows + length(num_pair) #sum all iterations to see how long the df should be
            
            split_sections[[file]][[length(split_sections[[file]])+1]] <- num_pair
          }
        }
      }

    #create a df where each row is one of these lists. 
      df_veg <- data.frame(matrix(NA_character_, nrow=length(total_rows), ncol=length(unique(all_headings_veg))),
                           stringsAsFactors = FALSE)
      colnames(df_veg) <- unique(all_headings_veg)
      rownum <- 1
      
      for(file in seq_along(results_veg)){
        for(a in seq_along(split_sections[[file]])){
          # Extract the current list of indices from split_sections
          templist <- split_sections[[file]][[a]]
          
          # Populate the first few columns with results_bio data (assuming it applies to all rows for this file)
          df_veg[rownum, 1] <- results_bio[[file]][[1]] #subscript out of bounds
          df_veg[rownum, 2] <- results_bio[[file]][[2]]
          df_veg[rownum, 3] <- results_bio[[file]][[3]] #THE COLUMN GETS RE-WRITTEN
          
          n_col <- 4 # Start filling from the 4th column
          
          # Extract elements from results_veg based on the indices in templist
          for(b in seq_along(templist)){
            df_veg[rownum, n_col] <- results_veg[[file]][[templist[[b]]]]
            n_col <- n_col + 1
          }
          
          # Move to the next row for the dataframe
          rownum <- rownum + 1
        }
      }

  ##Delete Vulnerability Score column ----
    df_veg <- df_veg %>% 
        select(-`Vegetation Group Vulnerability Score`)

#make Exposure Icon column for Anthony
df_veg[, 'Exposure_Icon'] <- "Extreme Heat, Drought, Vector Borne Disease, Invasive Species, Seasonal Timing, Fire/Flooding"

##references hanging indent ----
    #add REFERENCES SECTION HANGING INDENT <p style=padding-left:15px;text-indent:-15px;> 
    for(i in 1:nrow(df_bio)){
      df_bio$References[i]
      #replace each <p> to <p style=padding-left:15px;text-indent:-15px;>
      temp_string1 <- df_bio$References[i]
      temp_string2 <- stringr::str_replace_all(temp_string1, "<p>", "<p style=padding-left:15px;text-indent:-15px;>")
      df_bio$References[i] <- temp_string2
    }

##line breaks [manually input columns] ----

  numbblocks <- c(7) # Change to the columns that need line breaks between paragraphs
  #add blank line after each paragraph
  for(a in 1:length(numbblocks)){
    col_num <- numbblocks[[a]]
    for(b in 1:nrow(df_veg)){
      if(is.na(df_veg[[col_num]][b])) next
      
      #replace each </p> to </p> <br>
      temp_string <- df_veg[[col_num]][b]
      temp_string1 <- replace_all_except_last(temp_string, "</p>", "</p> <br>")
      df_veg[[col_num]][b] <- temp_string1
    }
  }

# run paragraph notation remover ----
cols_to_change <- c("SITEID", "New_Vegetation_Group", "Vegetation Group Vulnerability Score: Moderate/Near", 
                    "Vegetation Group Vulnerability Score: Moderate/Far", "Vegetation Group Vulnerability Score: High/Near", 
                    "Vegetation Group Vulnerability Score: High/Far")

df_veg <- p_be_gone(df_veg, cols_to_change)

df_bio <- p_be_gone(df_bio, "SITEID")

# add full SITENAME, SITEID ----
bio_and_veg <- list(df_bio, df_veg)

for(a in 1:length(bio_and_veg)){
  dataframe <- bio_and_veg[[a]]
  
  for(b in 1:nrow(dataframe)){
  installation_info <- readxl::read_xlsx("Installation_IDs.xlsx", sheet=1)
  
  #create SITENAME and assign the value from the corresponding row of the excel spreadsheet according to SITEID
  SITENAME <- installation_info$SITENAME[installation_info$SITEID == dataframe$SITEID[b]]
  
  #assign the correct SITENAME to that row of data
  dataframe[b,"SITENAME"] <- SITENAME
  
  #move the SITENAME to the correct row 
  dataframe <- dataframe %>% relocate(SITENAME, .after = SITEID)
  bio_and_veg[[a]] <- dataframe
  }
}

df_bio <- bio_and_veg[[1]]
df_veg <- bio_and_veg[[2]]

# If installation is qualitative, this will format and export the code correctly
if(qualitative == TRUE){
  # format code for the TerrestrialVegetation excel doc (groups)
  df_veg_groups <- df_bio %>% 
    select(c(1, 2, 5, 6)) %>% 
    mutate(OBJECTID = "") %>% 
    relocate(OBJECTID, .before = "SITENAME")
  # remove unnecessary <p> notation from SITENAME and SITEID
  cols_to_change <- c("SITENAME", "SITEID")
  df_veg_groups <- p_be_gone(df_veg_groups, cols_to_change)
  
  # format code for the SitewideTerrestrialVegetation excel doc
  df_sitewide <- df_bio %>% 
    select(-c(5:8)) %>% 
    mutate(OBJECTID = "") %>% 
    relocate(OBJECTID, .before = "SITENAME")
    
  # remove unnecessary <p> notation from SITENAME and SITEID
  cols_to_change <- c("SITENAME", "SITEID")
  df_sitewide <- p_be_gone(df_sitewide, cols_to_change)
  
  # Prep the two files for export:
  df_bio <- df_sitewide
  df_veg <- df_veg_groups
}

# Export final files ----
  ##export excel to 3ViewerPackages folder ----
    out_dir <- paste0(input_umbrella, input_installation_folder, "/3ViewerPackages/HTML_excels") 
    # ******** NOTE THAT THE FOLDER STRUCTURE MUST MATCH WHAT IS ABOVE ^^^ EXACTLY.  **********
    # CHANGE out_dir AS NEEDED IF THERE ARE ANY DIFFERENCES IN THE LOCATION YOU WANT TO SAVE TO.
    
    if (!dir.exists(out_dir)) dir.create(out_dir, recursive = TRUE)
  
    #bioclimatics file
    output_filename_bio <- paste0(project_name, "_Bioclimatics_HTML_formatted_", current_date, ".xlsx")
    write_xlsx(df_bio, file.path(out_dir, output_filename_bio)) #create file and save to 3ViewerPackages folder
    message("Conversion complete. XLSX saved to: ", file.path(out_dir, output_filename_bio))
    
    #vegetation group file
    output_filename_veg <- paste0(project_name, "_Vegetation_HTML_formatted", current_date, ".xlsx")
    write_xlsx(df_veg, file.path(out_dir, output_filename_veg)) #create file and save to 3ViewerPackages folder
    message("Conversion complete. XLSX saved to: ", file.path(out_dir, output_filename_veg))
    
  ##create shortcut to Word to HTML folder ----
    #bioclimatics shortcut
    out_full_path_bio <- file.path(out_dir, output_filename_bio) #save the path to the excel in 3ViewerPackages
    output_filelink_bio <- paste0(project_name, "_Bioclimatics_HTML_formatted_", current_date, ".lnk") #create shortcut name
    shortcut_location_bio <- file.path(input_dir, output_filelink_bio) #save the path to the future shortcut
    
    shell(paste0( #create shortcut to Word to HTML Conversion folder (this uses the Windows power shell)
      'powershell -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; ',
      '$s = $ws.CreateShortcut(\'', shortcut_location_bio, '\'); ',
      '$s.TargetPath = \'', out_full_path_bio, '\'; ',
      '$s.Save()"'
    )) 
    
    #vegetation shortcut
    out_full_path_veg <- file.path(out_dir, output_filename_veg) #save the path to the excel in 3ViewerPackages
    output_filelink_veg <- paste0(project_name, "_Vegetation_HTML_formatted_", current_date, ".lnk") #create shortcut name
    shortcut_location_veg <- file.path(input_dir, output_filelink_veg) #save the path to the future shortcut
    
    shell(paste0( #create shortcut to Word to HTML Conversion folder (this uses the Windows power shell)
      'powershell -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; ',
      '$s = $ws.CreateShortcut(\'', shortcut_location_veg, '\'); ',
      '$s.TargetPath = \'', out_full_path_veg, '\'; ',
      '$s.Save()"'
    )) 

# clean environment so that things can run properly for the next run  
#rm(list = ls()) 

