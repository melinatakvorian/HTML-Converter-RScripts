## Wildlife QC File
# CSU/CEMML - Melina Takvorian, melina.takvorian@colostate.edu
# Date: 2026.12.30


# This file is to be used to QC the files that were just Converted and put into a dataframe.
# The intent of this file is to expedite addressing errors that originate in the WORD files. 

# SITEIDs ----
## Are they all the same? If they are different, was that on purpose?


# STATUS ----
## Are there any missing FED Status, State or OtherStatus entries?

# Instalation Presence -----
## Are there any "Confirmed on the Installation" that have no BreedingPresence?
## Are there any "Potential to Exist" that have a BreedingPresence?


# Habitats ----
## Are there any blanks in the FirstHabitat column?

## Do these names match the Icons names EXACTLY?

# Vulnerability Score ----
# Is this in all caps?

# VulnColor -----
## not sure what to do here

# Confidence ----
## Is this in PascalCase?

# Confidence Number ----
## Are there any 'error, invalid input's?

# VulnSummary -----
## Is there a hex code assigned to the vulnerability score?

## Is there a line break for a summary with multiple paragraphs?

# NE_Text ----
## Are glossary terms bolded?

## Are there double-headings?

## Are there any periods at the end of the lists?

# NE_Level ----
## Are there any 'error, invalid input's?

# OE_Text ----
## Are glossary terms bolded?

## Are there double-headings?

## Are there any periods at the end of the lists?

# OE_Level ----
## Are there any 'error, invalid input's?

# AC_Text ----
## Are glossary terms bolded?

## Are there double-headings?

## Are there any missing periods at the end of the bullet points?

# AC_Level ----
## Are there any 'error, invalid input's?

# S_Text ----
## Are glossary terms bolded?

## Are there double-headings?

## Are there any missing periods at the end of the bullet points?

# S_Level ----
## Are there any 'error, invalid input's?

# References ----
## Are there hanging indents?

## Is United States punctuated correctly (depends between AF and Navy)?

# Overall ----
## Outside of the References section, are there instances of '&amp;', '&gt', or '&lt;'?

## Are all citations superscripted and at the end of the sentence?

## Is the same term getting bolded more than once in the same row/assessment?


