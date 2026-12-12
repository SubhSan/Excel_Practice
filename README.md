# 🎬 Movies Data Analysis & End-to-End Excel Portfolio

## 📌 Project Overview
This repository contains a comprehensive Microsoft Excel workbook built around a multi-table **Movies Database**. The project demonstrates an end-to-end data analytics workflow—from raw data ingestion, cleaning, and relational data modeling to advanced formula engineering, dynamic lookups, and interactive reporting.

---

## 🗂️ Dataset Schema & Structure
The workbook is structured around **5 core relational tables** covering Hollywood and Bollywood films:

1. **`movies` (39 Records)**
   * **Columns:** `movie_id` (Primary Key), `title`, `industry`, `release_year`, `imdb_rating`, `studio`, `language_id` (Foreign Key).
   * **Data Nuances:** Contains trailing spaces in titles/studios, missing (`NULL`) IMDb ratings, and blank studio entries.
2. **`financials` (40 Records)**
   * **Columns:** `movie_id` (Primary Key/Foreign Key), `budget`, `revenue`, `unit` (*Thousands, Millions, Billions*), `currency` (*INR, USD*).
   * **Data Nuances:** Mixed currency types and scaling units requiring standardization, plus unmatched IDs (e.g., `114`, `406`, `412`) for testing lookup error handling and join behaviors.
3. **`actors` (66 Records)**
   * **Columns:** `actor_id` (Primary Key), `name`, `birth_year`.
4. **`movie_actor` (87 Records)**
   * **Columns:** `movie_id` (Foreign Key), `actor_id` (Foreign Key).
   * **Purpose:** Bridge/junction table resolving the many-to-many relationship between movies and cast members.
5. **` languages` (8 Records)**
   * **Columns:** `language_id` (Primary Key), `name` (*Hindi, Telugu, Kannada, Tamil, English, French, Bengali, Gujarati*).

---

## 🛠️ Excel Skills & Techniques Practiced

### 1. Data Cleaning & Formatting
* **Text & String Manipulation:** Used `TRIM()`, `CLEAN()`, `PROPER()`, and `CONCAT()` / `TEXTJOIN()` to remove trailing whitespace (e.g., `"Thor: Ragnarok "`, `"Universal Pictures  "`) and standardize text fields.
* **Conditional Formatting:** Applied color scales to `imdb_rating`, data bars for `revenue` and `budget`, and custom formula rules to highlight missing values (`NULL` or blank studios) and outlier films (e.g., high ROI or low ratings like *Race 3*).
* **Custom Number Formatting:** Created dynamic currency displays (`₹` vs. `$`) and scaled unit formats (`M`, `B`, `K`).
* **Data Validation:** Built drop-down lists for `industry`, `currency`, and `language` to enforce data integrity.

### 2. Core & Statistical Functions
* **Logical Functions:** Implemented nested `IF()`, `IFS()`, `AND()`, `OR()`, and `IFERROR()` to handle missing ratings, categorize movies into eras/tiers (e.g., *Blockbuster*, *Hit*, *Flop*), and prevent `#N/A` errors during cross-table lookups.
* **Conditional Aggregations:** Used `SUMIFS()`, `COUNTIFS()`, `AVERAGEIFS()`, `MAXIFS()`, and `MINIFS()` to analyze revenue, budget, and average IMDb scores segmented by `industry`, `studio`, and `release_year`.
* **Date & Age Calculations:** Calculated actor ages at the time of each movie's release (`release_year - birth_year`) and current ages using `YEAR(TODAY())`.

### 3. Lookup & Reference Mastery
* **`XLOOKUP`:** Performed modern, bidirectional lookups to pull `revenue` and `budget` into the `movies` table, utilizing built-in `[if_not_found]` arguments for unmatched IDs (such as `movie_id` 106 missing from `financials`).
* **`INDEX` & `MATCH`:** Built flexible two-way and multi-criteria lookups using structured table references (`=Movies[[#Headers],[Budget]]`) to dynamically retrieve financial metrics without column-index fragility.
* **`VLOOKUP` & `HLOOKUP`:** Practiced exact-match (`FALSE`/`0`) vertical lookups to map `language_id` to language names, alongside horizontal lookups on transposed summary tables.
* **Dynamic Array Functions:** Utilized `FILTER()`, `UNIQUE()`, and `SORT()` to generate live, self-updating lists of top-rated films by studio or actor.

### 4. Power Query (ETL & Data Transformation)
* **Automated Ingestion & Cleaning:** Built repeatable ETL pipelines to trim text, replace `"NULL"` strings with true `null` values, and handle missing studio records.
* **Financial Normalization:** Added custom conditional columns in Power Query to convert all `budget` and `revenue` figures into a unified base unit (e.g., **Millions**) and standardized currency (**USD** or **INR**).
* **Merging & Appending:** Executed Left Outer, Inner, and Anti Joins between `movies` and `financials` to audit orphan records (`106`, `114`, `406`, `412`).

### 5. Data Modeling & Power Pivot
* **Star & Bridge Schema Design:** Loaded cleaned tables into the **Excel Data Model**, establishing `1-to-Many` relationships (`languages` → `movies`, `movies` → `financials`) and resolving the `Many-to-Many` actor relationship via the `movie_actor` bridge table.
* **DAX (Data Analysis Expressions):**
  * **Calculated Columns:** Created `Profit`, `Profit Margin %`, and `ROI` columns.
  * **Explicit Measures:** Authored reusable DAX measures using `SUM()`, `AVERAGE()`, `DIVIDE()`, `CALCULATE()`, and `RELATED()` to compute total normalized revenue, studio market share, and actor film counts.

### 6. Pivot Tables, Pivot Charts & Dashboards
* **Multi-Table Pivot Tables:** Leveraged the Data Model to slice financial performance by `language` and `actor` without flattening tables with formulas.
* **Interactive Controls:** Connected **Slicers** (`Industry`, `Language`, `Studio`) and **Timelines** (`Release Year`) across multiple Pivot Charts to build a cohesive analytical dashboard.

---

## 💡 Key Analytical Insights Explored
* **Currency & Unit Standardization:** Accurately comparing Bollywood blockbusters reported in **Billions of INR** (e.g., *RRR*, *K.G.F: Chapter 2*) against Hollywood releases reported in **Millions of USD** (e.g., *Avatar*, *Avengers: Endgame*).
* **Studio & Franchise Performance:** Evaluating average IMDb ratings versus box office returns across major studios like **Marvel Studios**, **Warner Bros. Pictures**, **Vinod Chopra Films**, and **Dharma Productions**.
* **Actor Filmography & ROI:** Tracking multi-film appearances (e.g., Chris Hemsworth, Aamir Khan, Shah Rukh Khan, Robert Downey Jr.) and their cumulative box office impact.

---

## 🚀 How to Use This Workbook
1. **Enable Content / Data Connections:** Upon opening the `.xlsx` file, click **Enable Content** if prompted so Power Query connections and the Data Model load properly.
2. **Refresh Data:** Go to **Data > Refresh All** (`Ctrl + Alt + F5`) to execute all Power Query transformations and update Pivot Tables.
3. **Explore Tabs:** Navigate through the worksheet tabs (Raw Data, Formula Practice, Power Query Outputs, Data Model Pivots, and Dashboard) to inspect formulas, DAX measures, and visual reports.
