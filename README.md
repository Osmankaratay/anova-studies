# Comparing group means with one-way and factorial ANOVA

**SPSS · Factorial ANOVA**  |  The estimated difference was nearly twice as large for Gentoo as for Chinstrap. This is why the interaction matters.

![Mean mass differences were 805 g in Gentoo, 675 g in Adelie and 412 g in Chinstrap.](results.png)

Two SPSS studies from my IST367 coursework at Hacettepe University. [Read the report in Turkish](report.pdf) or [download the 53 exported plots and tables](SPSS-figures.zip).

## 1. Do Steam game scores differ across publishers?
[Steam Metascore data](problem1_steam_metascore.sav) · 100 games across Electronic Arts, Ubisoft, SEGA and Square Enix.

The one-way ANOVA found evidence of differences in mean scores, F(3, 96) = 4.580, p = .005. The omnibus test alone does not identify the pairs. In SPSS_PNG_Ciktilar, see 14 for ANOVA, 15–16 for follow-up comparisons and 17 for the variance check. The comparison is observational.

## 2. Does the difference in body mass between sexes vary by species?
[Penguin data](problem2_penguen_iki_etkenli.sav) · 333 observations across three species and two sexes.

The interaction was significant, F(2, 327) = 8.757, p < .001. Interpret the difference within each species. See cikti2_PNG_Ciktilar outputs 29 and 36 for the model and the interaction plot.

## Reproduce the document
Open the SAV files in SPSS to inspect inputs. To rebuild the Word report, extract SPSS-figures.zip in this directory, keeping the two folder names. Install python-docx and run `python build_odev.py`. The script assembles saved outputs and text. Statistics are from the original SPSS run, not recomputed by the document builder. Student number removed.
