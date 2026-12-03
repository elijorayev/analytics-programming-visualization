# Assignment 2 (R): how to run it and explain it

This is graded work, so treat the files as a worked example. Read every chunk, run it yourself, put your own name on it, and rewrite the comments and interpretation paragraphs in your own words. You should be able to explain any line if your instructor asks.

## What's in the folder

- `insurance.csv`: the dataset (Kaggle, "Medical Cost Personal Datasets", 1,338 people, 7 columns).
- `Assignment2_Insurance_Analysis.Rmd`: the R Markdown file you submit (knitted).
- `Assignment2_Insurance_Analysis.pdf`: what the knitted result looks like (12 pages).

## Step 1. Install the tools (once)

1. Install **R** from https://cran.r-project.org and **RStudio Desktop** from https://posit.co/download/rstudio-desktop/.
2. Open RStudio and run this in the Console (bottom-left):
   ```r
   install.packages(c("rmarkdown", "knitr", "dplyr", "tidyr", "ggplot2", "tinytex"))
   tinytex::install_tinytex()   # LaTeX, needed to knit to PDF. Takes a few minutes.
   ```
3. Restart RStudio.

## Step 2. Open and knit

1. Put `insurance.csv` and the `.Rmd` file **in the same folder**.
2. In RStudio: File > Open File > choose the `.Rmd`.
3. Session > Set Working Directory > To Source File Location.
4. Change `author:` at the top to your name and student ID.
5. Click **Knit** (the ball-of-yarn button). A PDF appears next to the `.Rmd`. Submit that PDF (or use Publish > RPubs if your instructor prefers a link; for RPubs change `pdf_document` to `html_document`).

Tip: to run one chunk at a time while you study it, click the green ▶ in the chunk's top-right corner.

## Step 3. Where each requirement is (section numbers in the PDF)

| Brief requirement | Section | Key R code |
|---|---|---|
| Structure | 3 | `str()` |
| List variables | 4 | `names()` |
| Top 15 rows | 5 | `head(insurance, 15)` |
| User-defined function | 6 | `bmi_category()` (BMI to WHO category) |
| Filter rows | 7 | `filter(smoker == "yes" & age > 50)` |
| Dependent/independent, reshape, join | 8 | `select()`, `pivot_longer()`, `pivot_wider()`, `inner_join()` |
| Remove missing values | 9 | `is.na()`, `na.omit()` |
| Remove duplicates | 10 | `duplicated()` |
| Reorder descending | 11 | `arrange(desc(charges), desc(age))` |
| Rename columns | 12 | `rename()` |
| New variable with maths | 13 | `mutate(Cost_x2 = Insurance_Cost * 2, ...)` |
| Training set (random) | 14 | `set.seed(123)`, `sample()` |
| Summary statistics | 15 | `summary()` |
| Mean, median, mode, range | 16 | `mean()`, `median()`, custom `get_mode()`, `range()` |
| Scatter plot | 17 | `ggplot() + geom_point()` |
| Bar plot | 18 | `ggplot() + geom_col()` |
| Pearson correlation | 19 | `cor()`, `cor.test(method = "pearson")` |

## Step 4. Things you should be able to say out loud

- **Why this dataset?** It's real, small enough to understand, has a clear outcome (cost) and clear drivers.
- **Dependent vs independent:** `charges` is what we try to explain; age, sex, BMI, children, smoker and region are the explanations.
- **Missing values:** there are none (the check prints 0 for every column). `na.omit()` is still applied so the cleaning works on future data.
- **Duplicates:** one exact duplicate (row 582, a 19-year-old male non-smoker). The `id` column is left out of the check because every id is unique.
- **Why `set.seed(123)`?** So the "random" training rows are the same every time you knit. 70% training (936 rows), 30% test (401 rows).
- **Why write a mode function?** R's built-in `mode()` returns the data *type*, not the most frequent value.
- **Mean (13,279) > median (9,386):** the costs are right-skewed; a smaller group, mostly smokers, pays a lot.
- **Correlation:** age vs cost r = 0.30, p < 0.001: weak-to-moderate positive and significant. BMI vs cost r = 0.20.
- **Biggest finding:** smokers pay about 3 to 4 times more than non-smokers in every region.

## Make it your own (recommended)

Change at least a few things so the work reflects you: a different filter condition, a different user-defined function, a different pair of variables in the scatter or bar plot, and your own wording in every interpretation paragraph. Re-knit after each change and check the numbers in your text still match the output.
