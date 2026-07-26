rm(list = ls())

############################################################
## 0. Libraries
############################################################
suppressPackageStartupMessages({
        library(readxl)
        library(dplyr)
        library(tidyr)
        library(stringr)
        library(ggplot2)
        library(forcats)
        library(writexl)
        library(patchwork)
})

############################################################
## 1. Portable command-line inputs
## Usage:
## Rscript R/Fig_06_07_repeatability.R \
##   T1.xlsx T2.xlsx mapping.xlsx jaccard_panelist.xlsx [output_dir]
############################################################
args <- commandArgs(trailingOnly = TRUE)

if (length(args) < 4) {
        stop(
                "Usage: Rscript R/Fig_06_07_repeatability.R ",
                "<T1.xlsx> <T2.xlsx> <mapping.xlsx> ",
                "<jaccard_panelist.xlsx> [output_dir]"
        )
}

t1_raw_path <- normalizePath(args[[1]], mustWork = TRUE)
t2_raw_path <- normalizePath(args[[2]], mustWork = TRUE)
map_file <- normalizePath(args[[3]], mustWork = TRUE)
jaccard_panelist_path <- normalizePath(args[[4]], mustWork = TRUE)
output_dir <- if (length(args) >= 5) args[[5]] else dirname(t1_raw_path)
dir.create(output_dir, showWarnings = FALSE, recursive = TRUE)

combined_png <- file.path(output_dir, "Figure_PanelistRepeatability_PanelsAB_FINAL.png")
combined_pdf <- file.path(output_dir, "Figure_PanelistRepeatability_PanelsAB_FINAL.pdf")
out_xlsx     <- file.path(output_dir, "jaccard_panelist_summary.xlsx")

############################################################
## 2. Helpers
############################################################
parse_cata <- function(x) {
        if (length(x) != 1) x <- x[1]
        if (is.na(x)) return(character(0))
        x <- str_squish(as.character(x))
        if (x == "") return(character(0))
        if (tolower(x) %in% c("none", "na", "n/a")) return(character(0))
        v <- str_split(x, ";")[[1]] |> str_trim()
        v <- v[v != ""]
        v <- v[!tolower(v) %in% c("none", "na", "n/a")]
        unique(v)
}

q_type <- function(colname) {
        cn <- str_to_lower(colname)
        if (str_detect(cn, "ammonia")) return("Ammonia")
        if (str_detect(cn, "optional")) return("Optional")
        return("Parental")
}

extract_lm <- function(colname) str_extract(colname, "LM_\\d+")

jaccard_fun <- function(a, b) {
        a <- unique(a)
        b <- unique(b)
        if (length(a) == 0 && length(b) == 0) return(NA_real_)
        inter <- length(intersect(a, b))
        uni   <- length(union(a, b))
        if (uni == 0) return(NA_real_)
        inter / uni
}

############################################################
## 3. Read mapping
############################################################
lm_map_raw <- read_excel(map_file)

col_lmcode <- names(lm_map_raw)[str_to_lower(names(lm_map_raw)) %in% c("lm_code", "lmcode", "lm code")]
col_gid    <- names(lm_map_raw)[str_to_lower(names(lm_map_raw)) %in% c("gid")]

if (length(col_lmcode) != 1 || length(col_gid) != 1) {
        stop("Mapping file must contain columns for LM code and 'GID'. Found: ",
             paste(names(lm_map_raw), collapse = ", "))
}

lm_map <- lm_map_raw %>%
        transmute(
                LMCode = as.character(.data[[col_lmcode]]),
                GID    = as.character(.data[[col_gid]]),
                LM     = paste0("LM_", LMCode)
        ) %>%
        distinct(LM, LMCode, GID)

############################################################
## 4. Read T1/T2 and reshape long
############################################################
read_and_long <- function(path, timepoint_label) {
        raw     <- read_excel(path)
        lm_cols <- names(raw)[grepl("LM_\\d+", names(raw))]

        if (!("Your name" %in% names(raw))) stop("Missing column 'Your name' in: ", path)
        if (length(lm_cols) == 0) stop("No LM_### columns detected in: ", path)

        raw %>%
                rename(PanelistName = `Your name`) %>%
                mutate(
                        Timepoint   = timepoint_label,
                        PanelistKey = str_to_lower(str_squish(as.character(PanelistName)))
                ) %>%
                select(Timepoint, PanelistName, PanelistKey, all_of(lm_cols)) %>%
                pivot_longer(cols = all_of(lm_cols), names_to = "Question", values_to = "Response") %>%
                mutate(
                        LM       = extract_lm(Question),
                        Type     = vapply(Question, q_type, character(1)),
                        Response = as.character(Response)
                ) %>%
                filter(!is.na(LM))
}

t1_long <- read_and_long(t1_raw_path, "T1")
t2_long <- read_and_long(t2_raw_path, "T2")

panelists_both <- intersect(unique(t1_long$PanelistKey), unique(t2_long$PanelistKey))

############################################################
## 5. Build votes and LM-level panelist repeatability
############################################################
parental_long <- bind_rows(t1_long, t2_long) %>%
        filter(Type == "Parental")

votes <- parental_long %>%
        rowwise() %>%
        mutate(Category = list(parse_cata(Response))) %>%
        ungroup() %>%
        unnest(Category) %>%
        mutate(Category = str_squish(Category)) %>%
        filter(!is.na(Category), Category != "")

panel_sets <- votes %>%
        group_by(Timepoint, PanelistKey, PanelistName, LM) %>%
        summarise(Set = list(sort(unique(Category))), .groups = "drop") %>%
        filter(PanelistKey %in% panelists_both)

panel_pair <- panel_sets %>%
        select(Timepoint, PanelistKey, LM, Set) %>%
        pivot_wider(names_from = Timepoint, values_from = Set) %>%
        mutate(
                Jaccard = mapply(
                        function(a, b) {
                                if (is.null(a) || is.null(b)) return(NA_real_)
                                if (length(a) == 0 && length(b) == 0) return(NA_real_)
                                jaccard_fun(a, b)
                        },
                        T1, T2
                )
        ) %>%
        left_join(lm_map, by = "LM") %>%
        mutate(LMLabel = paste0("GID ", GID, " (", LM, ")"))

lm_medians <- panel_pair %>%
        group_by(LMLabel) %>%
        summarise(Med = median(Jaccard, na.rm = TRUE), .groups = "drop")

panel_pair_col <- panel_pair %>%
        left_join(lm_medians, by = "LMLabel")

############################################################
## 6. Panel A
############################################################
p_panel_a <- ggplot(
        panel_pair_col,
        aes(
                x    = fct_reorder(LMLabel, Jaccard, .fun = median, na.rm = TRUE),
                y    = Jaccard,
                fill = Med
        )
) +
        geom_boxplot(outlier.shape = 16, outlier.size = 2, color = "black") +
        geom_point(
                data = lm_medians,
                aes(x = fct_reorder(LMLabel, Med), y = Med),
                inherit.aes = FALSE,
                size = 2.5,
                color = "black"
        ) +
        geom_text(
                data = lm_medians,
                aes(x = fct_reorder(LMLabel, Med), y = Med, label = sprintf("%.2f", Med)),
                inherit.aes = FALSE,
                hjust = -0.25,
                size = 3.8,
                fontface = "bold",
                color = "black"
        ) +
        coord_flip() +
        scale_fill_gradient2(
                low      = "#D32F2F",
                mid      = "#FDD835",
                high     = "#388E3C",
                midpoint = 0.5,
                limits   = c(0, 1),
                name     = "Median\nJaccard"
        ) +
        scale_y_continuous(
                limits = c(0, 1),
                breaks = seq(0, 1, by = 0.2),
                expand = expansion(mult = c(0.02, 0.12))
        ) +
        labs(
                title    = "Panelist Repeatability by LM (T1 vs T2)",
                subtitle = "Distribution of panelist-level Jaccard similarity per sample.\nBox color = sample median Jaccard; dots/labels = sample median.",
                x = "LM (GID)",
                y = "Jaccard similarity (0–1)"
        ) +
        theme_minimal(base_size = 13) +
        theme(
                text             = element_text(color = "black"),
                plot.title       = element_text(face = "bold", size = 17),
                plot.subtitle    = element_text(size = 11),
                axis.text.y      = element_text(face = "bold", size = 14),
                axis.text.x      = element_text(face = "bold"),
                panel.grid.minor = element_blank(),
                legend.position  = "right",
                plot.margin      = margin(t = 5, r = 10, b = 5, l = 5)
        )

############################################################
## 7. Read panelist-summary input for Panel B
############################################################
jac <- read_excel(jaccard_panelist_path)

needed <- c("panelist_id", "LM", "jaccard")
if (!all(needed %in% names(jac))) {
        stop("Input must contain columns: ", paste(needed, collapse = ", "),
             "\nFound: ", paste(names(jac), collapse = ", "))
}

jac <- jac %>%
        mutate(
                panelist_id = as.character(panelist_id),
                LM          = as.character(LM),
                jaccard     = as.numeric(jaccard)
        )

############################################################
## 8. Panelist anonymization + summary
############################################################
panelist_map <- jac %>%
        distinct(panelist_id) %>%
        arrange(panelist_id) %>%
        mutate(panelist_blind = sprintf("P%02d", row_number()))

jac <- jac %>%
        left_join(panelist_map, by = "panelist_id")

lm_medians_b <- jac %>%
        group_by(LM) %>%
        summarise(lm_median_jaccard = median(jaccard, na.rm = TRUE), .groups = "drop")

panelist_summary <- jac %>%
        left_join(lm_medians_b, by = "LM") %>%
        mutate(
                ge_0_5 = jaccard >= 0.5,
                resid = jaccard - lm_median_jaccard
        ) %>%
        group_by(panelist_blind) %>%
        summarise(
                n_lms           = n(),
                jaccard_mean    = mean(jaccard, na.rm = TRUE),
                jaccard_median  = median(jaccard, na.rm = TRUE),
                pct_ge_0_5      = mean(ge_0_5, na.rm = TRUE),
                resid_mean      = mean(resid, na.rm = TRUE),
                resid_median    = median(resid, na.rm = TRUE),
                .groups = "drop"
        ) %>%
        arrange(desc(resid_mean), desc(jaccard_median)) %>%
        mutate(panelist_id_ord = reorder(panelist_blind, jaccard_median))

############################################################
## 9. Panel B
############################################################
p_panel_b <- ggplot(
        panelist_summary,
        aes(
                x = panelist_id_ord,
                y = jaccard_median,
                fill = resid_mean
        )
) +
        geom_col() +
        coord_flip() +
        geom_text(
                aes(label = sprintf("%.2f", jaccard_median)),
                hjust = -0.10,
                size = 4,
                fontface = "bold",
                color = "black"
        ) +
        scale_y_continuous(
                limits = c(0, 1),
                breaks = seq(0, 1, by = 0.3),
                expand = expansion(mult = c(0.02, 0.15))
        ) +
        scale_fill_gradient2(
                low = "red",
                mid = "white",
                high = "darkgreen",
                midpoint = 0,
                name = "LM-adjusted\nrepeatability"
        ) +
        labs(
                title    = "Panelist Repeatability Across Samples",
                subtitle = "Bar = median self-consistency; color = performance relative to sample difficulty.",
                x = "Panelist (blinded)",
                y = "Median Jaccard (0–1)"
        ) +
        theme_minimal(base_size = 14) +
        theme(
                text             = element_text(color = "black"),
                plot.title       = element_text(face = "bold", size = 17),
                plot.subtitle    = element_text(size = 11),
                axis.text.y      = element_text(face = "bold"),
                axis.text.x      = element_text(face = "bold"),
                panel.grid.minor = element_blank(),
                legend.position  = "right",
                plot.margin      = margin(t = 0, r = 10, b = 5, l = 5)
        )

############################################################
## 10. Combine A + B
############################################################
combined_plot <- p_panel_a / p_panel_b +
        plot_layout(heights = c(1.2, 1)) +
        plot_annotation(
                title = "Panelist Repeatability Across Samples and Individuals",
                tag_levels = "A",
                theme = theme(
                        text = element_text(color = "black"),
                        plot.title = element_text(face = "bold", size = 20, hjust = 0.5),
                        plot.tag = element_text(face = "bold", size = 18),
                        plot.tag.position = c(0.01, 0.99)
                )
        )

############################################################
## 11. Save combined figure
############################################################
ggsave(
        filename = combined_png,
        plot = combined_plot,
        width = 14,
        height = 15,
        dpi = 300,
        bg = "white",
        limitsize = FALSE
)

ggsave(
        filename = combined_pdf,
        plot = combined_plot,
        width = 14,
        height = 15,
        bg = "white",
        limitsize = FALSE
)

############################################################
## 12. Export panelist summary
############################################################
write_xlsx(
        list(
                Panelist_Summary = panelist_summary,
                LM_Medians = lm_medians_b
        ),
        out_xlsx
)

message("Done. Combined figure saved to:")
message(" - ", combined_png)
message(" - ", combined_pdf)
message("Panelist summary table saved to:")
message(" - ", out_xlsx)
