#
#
# Helpers voor algemeen gebruik.
#
#

# C-style print functie
printf = function (...) cat(paste(sprintf(...),"\n"))

## log levels
ERR = 1
WARN = 2
MSG = 3
DEBUG = 4

# Constanten voor onderdrukkingscodes in output-matrices
# (centraal gedefinieerd zodat add_suppression_flags, MakeExcel en MakeHtml dezelfde waarden gebruiken)
A_TOOSMALL = -1  # antwoordcategorie te klein of onder afkapwaarde
Q_TOOSMALL = -2  # hele vraag te weinig respondenten
Q_MISSING  = -3  # vraag geheel afwezig / verborgen crossing
A_EXACTZERO = -4 # exact nul procent

# functie om (fout)meldingen weer te geven
# middels het level kunnen verschillende niveau's worden aangegeven, waarbij een lager niveau
# altijd wordt weergegeven (dus msg("test", WARN) wordt ook getoond bij log.level = 3) 
# - msg kan een object of een sprintf-style string zijn
# - level moet een log level zijn
# - overige argumenten worden doorgegeven aan sprintf
msg = function (msg, ..., level = DEBUG) {
  # alleen output geven als het ewenste level gelijk is of hoger dan de gegeven waarde
  if (exists("log.level")) {
    if (level > log.level) {
      return()
    } 
  }
  
  # schrijf naar logbestand
  if (log.save) {
    if (is.character(msg)) {
      tryCatch({
        cat(sprintf(paste0("[%s - %s] ", msg, "\n"), Sys.time(), deparse(substitute(level)), ...), file = "log.txt", append=T)
      },
      error=function(e) { warning(paste0("Fout bij het schrijven naar de log: ", e)) })
      
    } else {
      tryCatch({
        cat(sprintf(paste0("[%s - %s] ", msg, "\n"), Sys.time(), deparse(substitute(level))), file = "log.txt", append=T)
      },
      error=function(e) { warning(paste0("Fout bij het schrijven naar de log: ", e)) })
    }
  }
  
  # geen gewenst level of level hoog genoeg; printen
  if (level == ERR) {
    if (is.character(msg))
      stop(sprintf(msg, ...))
    else
      stop(msg)
  } else if (level == WARN) {
    if (is.character(msg))
      message(sprintf(msg, ...))
    else
      message(msg)
  } else if (level == MSG) {
    if (is.character(msg))
      message(sprintf(msg, ...))
    else
      message(msg)
  } else {
    if (is.character(msg))
      printf(paste0(ifelse(level == DEBUG, "[DEBUG] ", ""), msg), ...)
    else
      print(msg)
  }
}

# identical() blijkt niet altijd goed te werken
# bij numerieke waarden kan identical() raar doen, bijv. 1,2,3 != 1,2,3 (volgens identical() dan)
# andersom doet all.equal het niet goed met kolommen met alleen NA
# vandaar dit gedrocht
identical.enough = function (x, y) {
  if (!all(dim(x) == dim(y))) {
    return(F)
  }
  
  is.identical = T
  for (i in 1:ncol(x)) {
    if (!isTRUE(all.equal(unname(x[,i]), unname(y[,i])))) {
      if (!(all(is.na(unname(x[,i]))) && all(is.na(unname(y[,i]))))) {
        is.identical = F
      }
    }
  }
  return(is.identical)
}

# functie om vergelijken met NA mogelijk te maken
# LET OP: de naam is ietwat verwarrend; de werking is juist NIET gelijk aan identical()
# identical() geeft één T/F, NA.identical geeft een lijst, zoals is.na() (zodat dit gecombineerd kan worden met andere selecties)
NA.identical = function (vect, cmp) {
  if (is.na(cmp)) {
    return(is.na(vect))
  } else {
    return(vect == cmp)
  }
}

# bepaal welke rijen meegeteld/getoond moeten worden op basis van dichotoom regels
add_dichotoom_flags = function (results, dichotoom, niet_dichotoom, algemeen) {
  if (!"val" %in% colnames(results)) {
    return(results)
  }
  if (is.null(algemeen$waarden_dichotoom)) {
    return(results)
  }

  dichotoom.vals = algemeen$waarden_dichotoom %>%
    str_split("\\|") %>%
    unlist() %>%
    str_split(",") %>%
    lapply(as.numeric)

  var_levels = results %>%
    filter(!is.na(val)) %>%
    group_by(var) %>%
    summarize(levels = list(sort(unique(suppressWarnings(as.numeric(val))))), .groups = "drop")

  var_flags = var_levels %>%
    mutate(
      is_dichotoom = case_when(
        var %in% niet_dichotoom ~ FALSE,
        var %in% dichotoom ~ TRUE,
        TRUE ~ purrr::map_lgl(levels, ~ {
          lv = .x
          if (length(lv) == 0) return(FALSE)
          isTRUE(all.equal(lv, c(0, 1))) ||
            isTRUE(all.equal(lv, c(0))) ||
            isTRUE(all.equal(lv, c(1))) ||
            any(purrr::map_lgl(dichotoom.vals, ~ identical(.x, lv)))
        })
      )
    ) %>%
    select(var, is_dichotoom)

  results %>%
    left_join(var_flags, by = "var") %>%
    mutate(
      is_dichotoom = if_else(
        coalesce(is_dichotoom, FALSE),
        !is.na(val) & suppressWarnings(as.numeric(val)) == 1,
        FALSE
      )
    )
}

count_tests <- function(
    results,
    algemeen,
    crossings_toetsen,
    indeling_rijen,
    dichotoom,
    niet_dichotoom
) {
  if (!"val" %in% colnames(results)) return(results)
  if (is.null(algemeen$waarden_dichotoom)) return(results)
  
  dichotoom.vals = algemeen$waarden_dichotoom %>%
    str_split("\\|") %>%
    unlist() %>%
    str_split(",") %>%
    lapply(as.numeric)
  
  levels = results %>%
    filter(!is.na(val)) %>%
    # Onderdrukte variabelen uitsluiten op basis van voorberekende var_suppressed
    filter(!var_suppressed) %>%
    group_by(dataset, subset, subset.val, var, crossing) %>%
    filter(!all(is.na(sign.vs))) %>%
    filter(!(is.na(sign))) %>%
    summarize(
      levels = list(sort(unique(suppressWarnings(as.numeric(val))))),
      .groups = "drop"
    ) %>%
    mutate(n_levels = purrr::map_int(levels, length))
  
  levels_expanded = levels %>%
    mutate(
      is_dichotoom = case_when(
        var %in% niet_dichotoom ~ FALSE,
        var %in% dichotoom ~ TRUE,
        TRUE ~ purrr::map_lgl(levels, ~ {
          lv = .x
          if (length(lv) == 0) return(FALSE)
          isTRUE(all.equal(lv, c(0, 1))) ||
            isTRUE(all.equal(lv, c(0))) ||
            isTRUE(all.equal(lv, c(1))) ||
            any(purrr::map_lgl(dichotoom.vals, ~ identical(.x, lv)))
        })
      )
    )
  
  indeling_rijen_vars <- indeling_rijen %>%
    filter(type == "var") %>%
    select(inhoud, waardes, verberg_crossings) %>%
    mutate(verberg_crossings = !is.na(verberg_crossings))
  
  
  if(length(crossings_toetsen) > 0){
    crossings_toetsen_tibble <- tibble(
      crossing = names(crossings_toetsen),
      crossings_toetsen = unname(crossings_toetsen)
    )
  } else {
    # Lege tibble maken om errors te voorkomen bij left_join als crossings_toetsen leeg is
    crossings_toetsen_tibble <- tibble(
      crossing = NA,
      crossings_toetsen = NA
    )
  }
  
  
  levels_expanded %>%
    left_join(indeling_rijen_vars, by = join_by(var == inhoud)) %>%
    left_join(crossings_toetsen_tibble, by = join_by(crossing)) %>%
    mutate(
      n_sign_tests = case_when(
        # Volgorde hier is erg belangrijk!
        !is.na(crossing) & coalesce(crossings_toetsen, FALSE) == FALSE ~ 0,
        # verberg_crossings is al verwerkt in var_suppressed, maar ook hier expliciet
        !is.na(crossing) & coalesce(verberg_crossings, FALSE) == TRUE  ~ 0,
        !is.na(waardes) ~ purrr::map_int(stringr::str_split(waardes, "\\|"), length),
        is_dichotoom    ~ 1L,
        .default        = n_levels
      )
    )
}

# Voeg onderdrukkingsvlaggen toe aan results:
# - n_question: totaal aantal respondenten per vraag (som van n.unweighted per kolomgroep)
# - suppression: onderdrukkingscode per rij (zie codes hieronder)
# - var_suppressed: TRUE als de variabele als geheel onderdrukt is
#
# Onderdrukkingscodes:
#   0  = zichtbaar
#  -1  = A_TOOSMALL  : antwoordcategorie te klein of onder afkapwaarde
#  -2  = Q_TOOSMALL  : hele vraag te weinig respondenten
#  -3  = Q_MISSING   : vraag geheel afwezig / verborgen crossing
#  -4  = A_EXACTZERO : exact nul procent (telt niet mee voor var_suppressed)
#
# Parameters:
#   results        - dataframe met berekende percentages
#   algemeen       - configuratietabel met drempelwaarden
#   indeling_rijen - configuratietabel met verberg_crossings per variabele
add_suppression_flags <- function(results, algemeen, indeling_rijen) {
  # Haal verberg_crossings op per variabele uit de tabelindeling
  verberg_crossings_lookup <- indeling_rijen %>%
    filter(type == "var") %>%
    select(inhoud, verberg_crossings) %>%
    mutate(verberg_crossings = !is.na(verberg_crossings))

  results %>%
    left_join(verberg_crossings_lookup, by = c("var" = "inhoud")) %>%
    mutate(verberg_crossings = coalesce(verberg_crossings, FALSE)) %>%
    # Bereken vraag-niveau statistieken per kolomgroep
    group_by(var, dataset, subset, subset.val, year, crossing, crossing.val, sign.vs) %>%
    mutate(
      n_question = sum(n.unweighted, na.rm = TRUE),
      all_na = all(is.na(perc.weighted)),
      # Exact nul (n=0) telt niet mee als 'te klein antwoord'; die krijgen A_EXACTZERO
      any_answer_toosmall = any(
        n.unweighted > 0 & n.unweighted < algemeen$min_observaties_per_antwoord,
        na.rm = TRUE
      )
    ) %>%
    ungroup() %>%
    mutate(
      suppression = case_when(
        # Kolomniveau: verberg_crossings is gezet en dit is een crossing-kolom
        verberg_crossings & !is.na(crossing)                                      ~ Q_MISSING,
        # Kolomniveau: alle waarden zijn NA
        all_na                                                                    ~ Q_MISSING,
        # Kolomniveau: geen respondenten
        n_question == 0                                                           ~ Q_MISSING,
        # Kolomniveau: te weinig respondenten voor de hele vraag
        n_question < algemeen$min_observaties_per_vraag                           ~ Q_TOOSMALL,
        # Celniveau: exact nul (vóór de n.unweighted check, want n=0 impliceert perc=0)
        perc.weighted == 0                                                        ~ A_EXACTZERO,
        # Kolomniveau: een antwoord te klein én config zegt hele vraag onderdrukken
        any_answer_toosmall & algemeen$vraag_verbergen_bij_missend_antwoord       ~ A_TOOSMALL,
        # Celniveau: dit specifieke antwoord te weinig respondenten
        n.unweighted < algemeen$min_observaties_per_antwoord                      ~ A_TOOSMALL,
        # Celniveau: onder de afkapwaarde
        perc.weighted <= algemeen$afkapwaarde_antwoord & perc.weighted > 0        ~ A_TOOSMALL,
        TRUE                                                                      ~ 0L
      )
    ) %>%
    # var_suppressed: TRUE als de variabele als geheel onderdrukt is
    # A_EXACTZERO (-4) telt hierbij niet mee als onderdrukking
    group_by(dataset, subset, subset.val, year, crossing, var, val) %>%
    mutate(var_suppressed = !all(suppression == 0 | suppression == A_EXACTZERO)) %>%
    ungroup() %>%
    # Tijdelijke hulpkolommen opruimen
    select(-all_na, -any_answer_toosmall, -verberg_crossings)
}

# Het omschrijven van resultaten naar gestandaardiseerde cijfers kost wat werk.
# De truc is om de totaalkolommen, waar gewenst, opnieuw te berekenen o.b.v de onderliggende crossings
# en vervolgens de toetsing (indien gewenst) opnieuw uit te voeren.
# TODO: Toetsing op n van doelpopulatie of bronpopulatie?
standardize_results = function (results, col.design, std) {
  if (!any(col.design$standardize)) return(results)
  
  msg("Start herberekenen resultaten o.b.v standaardisatie.", level=MSG)
  
  results$perc.weighted.old = results$perc.weighted
  
  # kolomnamen herschrijven om de merge() zometeen makkelijker te maken
  std = std[,c("crossing", "val", "n")]
  colnames(std)[2] = "crossing.val"
  
  if (is.null(subsetmatches) || !any(std$n == -1)) {
    # geen subsets, of geen populatie per subset; herberekening 1x
    results = standardize_results_subset(results, col.design, NA, NA, std)
  } else {
    # wel subsets, doorlopen per tabellenboek
    subsetvals = subsetmatches[, 1]
    names(subsetvals) = rownames(subsetmatches)
    for (s in 1:length(subsetvals)) {
      if (sum(results$subset == colnames(subsetmatches)[1] & results$subset.val == subsetvals[s], na.rm=T) < 1) next 
      
      results = standardize_results_subset(results, col.design, colnames(subsetmatches)[1], subsetvals[s], std)
    }
  }
  
  msg("Herberekening afgerond. %d waarden opnieuw berekend.", sum(results$std.calc), level=MSG)
  
  return(results)
}

# daadwerkelijke herberekening van de resultaten
standardize_results_subset = function (results, col.design, subset, subset.val, std) {
  for (i in 1:nrow(std)) {
    if (std$n[i] != -1) next
    
    # n = base wordt -1 in de code, dus deze moeten we vervangen door het aantal deelnemers in deze subset
    # dit is het makkelijkste te doen door de eerste kolom te nemen waarin deze crossing wordt weergegeven
    col.index = which(col.design$crossing == std$crossing[i] & col.design$crossing.val == std$crossing.val[i] & !col.design$internal) |>
      first()
    
    if (length(which(n_resp$col == col.index & n_resp$crossing == std$crossing[i] & n_resp$subset == subset.val)) == 0) {
      std$n[i] = 0
    } else {
      std$n[i] = n_resp$n[which(n_resp$col == col.index & n_resp$crossing == std$crossing[i] & n_resp$subset == subset.val)]
    }
  }
  
  subset.name = names(subset.val)
  subset.val = unname(subset.val)
  
  for (i in which(col.design$standardize)) {
    if (!col.design$standardize[i]) next
    
    msg("Kolom %d wordt gestandaardiseerd.", i, level=DEBUG)
    
    subset.col = NA
    if (!is.na(col.design$subset[i])) {
      subset.col = subset.val
      if (col.design$subset[i] != subset) {
        subset.col = subsetmatches[subsetmatches[,1] == subset.val, col.design$subset[i]]
      }
    }
    
    selection = NA.identical(results$dataset, col.design$dataset[i]) & NA.identical(results$subset, col.design$subset[i]) &
      NA.identical(results$subset.val, subset.col) & NA.identical(results$year, col.design$year[i])
    
    col.total = which(selection & is.na(results$crossing) & NA.identical(results$sign.vs, col.design$test.col[i]))
    
    for (c in col.total) {
      # het trucje is vrij makkelijk, alleen het terugvinden van de data is ingewikkeld
      # we willen [perc crossing1] * [gewenste n1] + [perc crossing2] * [gewenste n2] + ... / [totaal gewenste n] doen
      
      base_data = results[which(selection & results$var == results$var[c] & results$val == results$val[c] & !is.na(results$crossing)),]
      if (nrow(base_data) == 0) next # 0 gestandaardiseerd is nog steeds 0
      base_data = merge(base_data, std, by=c("crossing", "crossing.val"), all.y=T)
      # missende waardes zijn niet aanwezig in results; hiervoor kunnen we 0 aannemen als percentage, want 0*n = 0
      base_data$perc.weighted[is.na(base_data$perc.weighted)] = 0
      # [perc1] * [gewenste n1] ... (n is afkomstig uit standaardisatie)
      base_data$n.std = base_data$perc.weighted / 100 * base_data$n
      results$perc.weighted[c] = sum(base_data$n.std) / sum(base_data$n) * 100
      results$n.pop.std[c] = sum(base_data$n)
      results$n.std[c] = sum(base_data$n.std)
      # significantie moeten we opnieuw berekenen na afloop
      results$sign[c] = NA
      results$std.calc[c] = T
      
      msg("Totaalkolom variabele %s voor subset %s (%s), jaar %d: was %.2f, nu %.2f", results$var[c], results$subset[c], results$subset.val[c], results$year[c],
          results$perc.weighted.old[c], results$perc.weighted[c], level=DEBUG)
    }
  }
  
  # nu voor alles wat een significantie nodig heeft weer een nieuwe berekenen
  for (i in which(col.design$standardize & !is.na(col.design$test.col))) {
    subset.col = NA
    if (!is.na(col.design$subset[i])) {
      subset.col = subset.val
      if (col.design$subset[i] != subset) {
        subset.col = subsetmatches[subsetmatches[,1] == subset.val, col.design$subset[i]]
      }
    }
    
    subset.col.against = NA
    if (!is.na(col.design$subset[col.design$test.col[i]])) {
      subset.col.against = subset.val
      if (col.design$subset[col.design$test.col[i]] != subset) {
        subset.col.against = subsetmatches[subsetmatches[,1] == subset.val, col.design$subset[col.design$test.col[i]]]
      }
    }
    
    selection = NA.identical(results$dataset, col.design$dataset[i]) & NA.identical(results$subset, col.design$subset[i]) &
      NA.identical(results$subset.val, subset.col) & NA.identical(results$year, col.design$year[i]) &
      is.na(results$crossing) & # alleen totaalkolommen
      NA.identical(results$sign.vs, col.design$test.col[i]) & is.na(results$sign) # results$sign is hierboven gereset voor de bewerkte cijfers
    
    selection.against = NA.identical(results$dataset, col.design$dataset[col.design$test.col[i]]) &
      NA.identical(results$subset, col.design$subset[col.design$test.col[i]]) &
      NA.identical(results$subset.val, subset.col.against) & NA.identical(results$year, col.design$year[col.design$test.col[i]]) &
      is.na(results$crossing) & # alleen totaalkolommen
      NA.identical(results$sign.vs, col.design$test.col[col.design$test.col[i]])
    
    base_data = results[which(selection),]
    against = results[which(selection.against),]
    
    if (nrow(base_data) == 0) next
    
    for (r in 1:nrow(base_data)) {
      against_row = against[which(against$var == base_data$var[r] & against$val == base_data$val[r]),]
      if (nrow(against_row) != 1) browser()
      n_pos = against_row$n.weighted
      n_neg = (against_row$n.weighted/against_row$perc.weighted*100) - n_pos
      if (!is.na(against_row$n.std)) {
        n_pos = against_row$n.std
        n_neg = against_row$n.pop.std - n_pos
      }
      
      crosstable = matrix(c(base_data$n.std[r], base_data$n.pop.std[r] - base_data$n.std[r], n_pos, n_neg), nrow=2, ncol=2)
      if (any(is.na(crosstable))) next # testen op lege data is nogal zinloos
      
      tryCatch({
        test = chisq.test(crosstable)
        results$sign[which(NA.identical(results$dataset, base_data$dataset[r]) & NA.identical(results$subset, base_data$subset[r]) &
                       NA.identical(results$subset.val, base_data$subset.val[r]) & NA.identical(results$year, base_data$year[r]) &
                       is.na(results$crossing) & results$var == base_data$var[r] & results$val == base_data$val[r] &
                       NA.identical(results$sign.vs, base_data$sign.vs[r]) & is.na(results$sign))] = test$p.value
      }, error=\(x) { browser() })
    }
  }
  
  return(results)
}
