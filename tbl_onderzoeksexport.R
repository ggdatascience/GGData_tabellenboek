#
#
# Het tabellenboekscript verzamelt enorm veel data en voert een flink aantal testen uit.
# Deze data kan, naast gebruik voor een tabellenboek, ook handig zijn voor intern gebruik
# bij analyses. De resultaten zijn in theorie te lezen vanuit de map resultaten_csv, maar
# dit is niet bijzonder mensvriendelijk. Daarom kan dit script gebruikt worden om de
# resultaten om te zetten naar een fijner formaat.
#
# Let op: dit script kan alleen worden uitgevoerd NADAT de tabellenboeken zijn gemaakt.
# Voer dus eerst tbl_maken.R uit, en daarna pas dit script.
#
#

suppressPackageStartupMessages(library(tidyverse))
library(openxlsx)
library(this.path)

source("tbl_helpers.R")
# niveau van weergave van meldingen
# mogelijke waarden: ERR / WARN / MSG / DEBUG, waarbij een hoger niveau melding altijd weergegeven wordt
# als het level op MSG staat en er zou een WARN worden weergegeven is deze dus zichtbaar (maar andersom niet)
# in het dagelijks gebruik is MSG ruim voldoende, zet DEBUG alleen aan bij het doorgeven van foutmeldingen aan de werkgroep
setwd(dirname(this.path()))
log.level = DEBUG
# log opslaan naar een tekstbestand?
log.save = T

{
  config.file = choose.files(caption="Selecteer configuratiebestand...",
                             filters=c("Excel-bestand (*.xlsx)","*.xlsx"),
                             multi=F)
  #config.file = "configuratieVO.xlsx"
  if (!str_ends(config.file, ".xlsx")) msg("Configuratiebestand dient een Excel-bestand te zijn.", ERR)
  setwd(dirname(config.file))
  
  if (!file.exists(sprintf("resultaten_csv/results_%s.csv", basename(config.file))) ||
      !file.exists(sprintf("resultaten_csv/varlabels_%s.csv", basename(config.file)))) {
    stop("Geen resultaten gevonden voor dit configuratiebestand. Voer eerst tbl_maken.R uit.")
  }
  
  sheets = c("datasets", "onderdelen", "labelcorrectie", "crossings", "standaardisatie")
  for (sheet in sheets) {
    tmp = read.xlsx(config.file, sheet=sheet)
    if (ncol(tmp) == 1) tmp = tmp[[1]]
    assign(sheet, tmp, envir=.GlobalEnv)
  }
  rm(tmp)
  
  results = read.csv(sprintf("resultaten_csv/results_%s.csv", basename(config.file)), fileEncoding="UTF-8")
  var_labels = read.csv(sprintf("resultaten_csv/varlabels_%s.csv", basename(config.file)), fileEncoding="UTF-8")
  kolom_opbouw = read.csv(sprintf("resultaten_csv/settings_%s.csv", basename(config.file)), fileEncoding="UTF-8")
  
  # standaardisatie?
  if (nrow(standaardisatie) > 0) {
    if (any(!standaardisatie$crossing %in% crossings)) {
      msg("Fout bij het inlezen van de standaardisatieconfiguratie: de variabele(n) %s zijn geen crossings.",
          str_c(setdiff(standaardisatie$crossing, crossings), collapse=", "), level=ERR)
    }
    
    # toegestane waarden in de kolom waarde zijn volledige labelmatches, of waardematches
    standaardisatie$val = str_extract(standaardisatie$waarde, "\\d+")
    standaardisatie$val[is.na(standaardisatie$val)] = sapply(which(is.na(standaardisatie$val)), \(r) {
      as.numeric(var_labels$val[var_labels$var == standaardisatie$crossing[r] & var_labels$label == standaardisatie$waarde[r]])
    }) %>% unlist()
    standaardisatie$n = standaardisatie$populatie
    standaardisatie$n[standaardisatie$n == "subset"] = -1
    standaardisatie$n = as.numeric(standaardisatie$n)
    
    if (any(is.na(standaardisatie$val)) || any(is.na(standaardisatie$n))) {
      msg("Fout bij het inlezen van de standaardisatieconfiguratie: Er is een onjuiste waarde of populatie opgegeven in rij(en) %s.",
          str_c(which(is.na(standaardisatie$val) | is.na(standaardisatie$n)), collapse=", "), level=ERR)
    }
    
    # zijn er gestandaardiseerde resultaten beschikbaar?
    if (file.exists(sprintf("resultaten_csv/results_std_%s.csv", basename(config.file)))) {
      results = read.csv(sprintf("resultaten_csv/results_std_%s.csv", basename(config.file)), fileEncoding="UTF-8")
    } else {
      # subsetmatches is nodig voor standardize_results()
      if (any(!is.na(kolom_opbouw$subset))) {
        leadingsubset = kolom_opbouw$subset[which(!is.na(kolom_opbouw$subset))[1]]
        leadingcol = min(kolom_opbouw$col.index[which(!is.na(kolom_opbouw$subset))[1]])
        
        labels_possible = var_labels[var_labels$var == leadingsubset & var_labels$val != "var",]
        subsetvals = setNames(labels_possible$val, labels_possible$label)
        
        if (sum(!is.na(unique(kolom_opbouw$subset))) > 1) {
          # bij meer dan één subset de tweede af laten hangen van de eerste
          possiblesubsets = unique(kolom_opbouw$subset[which(!is.na(kolom_opbouw$subset) & kolom_opbouw$subset != leadingsubset)])
          
          subsetmatches = matrix(nrow=length(subsetvals), ncol=length(possiblesubsets)+1)
          colnames(subsetmatches) = c(leadingsubset, possiblesubsets)
          subsetmatches[,1] = subsetvals
          rownames(subsetmatches) = names(subsetvals)
          
          # mogelijke matches doorlopen
          for (s in 1:length(subsetvals)) {
            for (p in 1:length(possiblesubsets)) {
              matches = as.numeric(unique(data[[possiblesubsets[p]]][data[[leadingsubset]] == subsetvals[s]]))
              matches = matches[!is.na(matches)]
              
              if (length(matches) > 1) {
                msg("Let op: aanvullende subset %s heeft %d mogelijkheden in de dataset: %s. Dit is niet mogelijk voor berekening; enkel eerste optie gebruikt.",
                    possiblesubsets[p], length(matches), str_c(matches, collapse=", "), level=WARN)
                matches = matches[1]
              } else if (length(matches) == 0) {
                matches = NA
              }
              
              subsetmatches[s,p+1] = matches
            }
          }
        } else {
          subsetmatches = matrix(subsetvals, ncol=1)
          colnames(subsetmatches) = leadingsubset
          rownames(subsetmatches) = names(subsetvals)
        }
      } else {
        subsetmatches = NULL
      }
      
      results = standardize_results(results, kolom_opbouw, standaardisatie)
    }
  }
  
  # labels toevoegen
  results = results %>%
    mutate(dataset=datasets$naam_dataset[dataset]) %>%
    mutate(crossing.val=as.character(crossing.val), val=as.character(val), subset.val=as.character(subset.val)) %>%
    left_join(var_labels %>% filter(val == "var") %>% select(-val) %>% rename(crossing.lab=label), by=c("crossing"="var")) %>% # crossing
    relocate(crossing.lab, .after=crossing) %>%
    left_join(var_labels %>% filter(val != "var") %>% rename(crossing.val.lab=label), by=c("crossing"="var", "crossing.val"="val")) %>% # crossing - waarde
    unite(crossing.val, crossing.val, crossing.val.lab, sep=" - ") %>%
    left_join(var_labels %>% filter(val == "var") %>% select(-val) %>% rename(var.lab=label), by="var") %>% # variabele
    relocate(var.lab, .after=var) %>%
    left_join(var_labels %>% filter(val != "var") %>% rename(val.lab=label), by=c("var", "val")) %>% # variabele - waarde
    unite(val, val, val.lab, sep=" - ") %>%
    left_join(var_labels %>% filter(val != "var") %>% rename(subset.val.lab=label), by=c("subset"="var", "subset.val"="val")) %>% # subset - waarde
    unite(subset.val, subset.val, subset.val.lab, sep=" - ") %>%
    distinct() %>%
    rename(p=sign)
  
  # labels voor totaalkolommen
  results$sign.vs[which(is.numeric(results$sign.vs) & results$sign.vs > 0)] = sprintf("Totaal %s (subset %s, jaar %d)",
                                                                               datasets$naam_dataset[kolom_opbouw$dataset[results$sign.vs[which(is.numeric(results$sign.vs) & results$sign.vs > 0)]]],
                                                                               kolom_opbouw$subset[results$sign.vs[which(is.numeric(results$sign.vs) & results$sign.vs > 0)]],
                                                                               kolom_opbouw$year[results$sign.vs[which(is.numeric(results$sign.vs) & results$sign.vs > 0)]])
  results$sign.vs[which(results$sign.vs == "0")] = "binnen crossing"
  
  # we gaan door de resultaten loopen per subset, en dan per subsetwaarde
  # dat klinkt abstract, maar in de praktijk betekent dat zoiets als per databestand, per gemeente
  results = results %>%
    group_by(subset, subset.val)
  subsets = group_keys(results)
  for (i in 1:nrow(subsets)) {
    if (!is.na(subsets$subset[i])) {
      filename = sprintf("onderzoek_%s_%s.xlsx", subsets$subset[i], subsets$subset.val[i])
    } else {
      filename = "onderzoek_totalen.xlsx"
    }
    filename = str_replace(filename, "/|\\\\", "_")
    
    output = results[group_rows(results)[[i]],] %>% ungroup() %>% select(-subset, -subset.val)
    
    write.xlsx(output, paste0("output/", filename), firstActiveRow=2, withFilter=T)
  }
  
  msg("Er zijn %d Excelbestanden geplaatst in de map output, allemaal met de prefix onderzoek_.", nrow(subsets), level=MSG)
}

