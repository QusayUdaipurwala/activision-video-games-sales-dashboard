# Activision Video Game Sales Analysis & Excel Dashboard

## 1. Project Overview

This project focuses on analysing historical video game sales data to identify trends and patterns across gaming platforms, genres, geographical regions, and individual game titles.

Using **Microsoft Excel**, I performed data cleaning, data aggregation, exploratory data analysis (EDA), and data visualisation to transform raw sales data into meaningful insights.

The project features an interactive Excel dashboard containing six Key Performance Indicators (KPIs), six visualisations, and a Genre Slicer that allows users to dynamically explore sales performance across different game genres.

The dashboard combines PivotTables, PivotCharts, and formula-linked helper ranges to provide interactive filtering across five of the six visualisations.

## 2. Dashboard Preview

The following dashboard presents the key metrics and visualisations developed during the analysis.

![Activision Video Game Sales Dashboard](Screenshots/Dashboard1.png)

## 3. Project Objectives

The primary objectives of this project were to:

- Analyse global video game sales across different gaming platforms.
- Identify yearly trends and changes in video game sales.
- Examine the contribution of different geographical regions to global sales.
- Identify the top 10 best-selling video game titles.
- Compare global sales performance across different game genres.
- Understand the distribution of sales across individual video game titles.
- Introduce interactive filtering to explore sales performance by genre.

## 4. Dataset Overview

The dataset used in this project is the **Video Game Sales dataset**, obtained from Kaggle.

It contains historical video game sales information, including game titles, platforms, release years, genres, publishers, and regional sales figures.

For this analysis, the dataset was filtered to include records published by **Activision**.

### Dataset Attributes

| Column | Description |
|---|---|
| Rank | Overall ranking of the video game based on sales |
| Name | Name of the video game |
| Platform | Gaming platform on which the game was released |
| Year | Year of release |
| Genre | Category or genre of the video game |
| Publisher | Company responsible for publishing the game |
| NA_Sales | Sales in North America (millions) |
| EU_Sales | Sales in Europe (millions) |
| JP_Sales | Sales in Japan (millions) |
| Other_Sales | Sales in other geographical regions (millions) |
| Global_Sales | Total worldwide sales (millions) |

**Dataset Source:** [Video Game Sales Dataset – Kaggle](https://www.kaggle.com/datasets/gregorut/videogamesales)

## 5. Data Cleaning and Preparation

Before performing the analysis, the dataset was examined and prepared to ensure consistency and reliability.

The following steps were performed:

- Identified missing values across the dataset.
- Found missing records in the `Year` and `Publisher` columns.
- Removed records containing missing values in these two columns.
- Filtered the dataset to include only games published by Activision.
- Prepared the cleaned dataset for further analysis.
- Used the cleaned dataset as the source for PivotTables and PivotCharts.

After cleaning and filtering, the final dataset contained **952 Activision video game records**.

The prepared dataset was subsequently used to generate summaries and visualisations in Excel.

## 6. Tools and Technologies Used

| Tool / Feature | Purpose |
|---|---|
| Microsoft Excel | Data analysis and dashboard development |
| PivotTables | Data aggregation and summarisation |
| PivotCharts | Interactive visual representation of analytical results |
| Excel Slicer | Dynamic filtering of dashboard visualisations by genre |
| Cell Referencing | Linking PivotTable results to helper ranges |
| IF Function | Handling zero values and displaying clean chart data |
| Conditional Formatting | Highlighting important values |
| Sorting and Filtering | Organising and exploring data |
| Treemap Chart | Comparing sales contributions across genres |
| Histogram | Analysing the distribution of game sales |

## 7. Key Performance Indicators (KPIs)

Six KPIs were created using Excel PivotTables to provide a consolidated overview of regional and global video game sales.

### KPI Summary

| KPI | Value | Calculation |
|---|---:|---|
| North America Sales | 424.34 Million | SUM of NA_Sales |
| Europe Sales | 212.33 Million | SUM of EU_Sales |
| Japan Sales | 6.40 Million | SUM of JP_Sales |
| Other Regions Sales | 74.35 Million | SUM of Other_Sales |
| Global Sales | 717.74 Million | SUM of Global_Sales |
| Total Games | 952 | COUNT of Name |

### KPI Dashboard

![KPI Overview](Screenshots/KPI.png)

These KPIs provide a quick overview of regional sales contributions, total global sales, and the number of game records included in the analysis.

## 8. Exploratory Data Analysis (EDA)

Six visualisations were developed using Excel PivotCharts and other charting features to answer the analytical questions established at the beginning of the project.

### 8.1 Global Sales Across Different Platforms

![Platform Sales](Screenshots/Column.png)

**Objective:** Identify which gaming platforms have generated the highest global sales.

**Analysis:** This column chart compares the cumulative global sales of different gaming platforms, helping identify platforms with stronger overall sales performance.

### 8.2 Yearly Global Sales Trend

![Yearly Sales](Screenshots/Line.png)

**Objective:** Examine how video game sales have changed over the years.

**Analysis:** The line chart illustrates the yearly trend in global video game sales, making it easier to observe periods of growth, decline, and changes in overall sales performance.

### 8.3 Regional Global Sales Contribution

![Regional Sales](Screenshots/Pie.png)

**Objective:** Understand the geographical distribution of video game sales.

**Analysis:** This pie chart compares the contribution of four geographical regions: North America, Europe, Japan, and Other Regions.

It provides a visual representation of how global video game sales are distributed across these markets.

### 8.4 Top 10 Games by Global Sales

![Top 10 Games](Screenshots/Bar.png)

**Objective:** Identify the ten best-selling video game titles in the dataset.

**Analysis:** This horizontal bar chart ranks individual game titles according to their combined global sales, highlighting the most commercially successful titles.

Sales across different platforms are aggregated for each game title to calculate its overall global sales.

### 8.5 Global Sales Distribution by Genre

![Genre Sales](Screenshots/Heatmap.png)

**Objective:** Identify which video game genres contribute the most to global sales.

**Analysis:** The Treemap chart represents the relative contribution of different game genres to total global sales.

The size of each rectangle corresponds to the sales value of its respective genre, making it easier to compare the performance of different categories.

### 8.6 Distribution of Global Sales Across Individual Games

![Sales Distribution](Screenshots/Histogram.png)

**Objective:** Understand how global sales are distributed across individual video game titles.

**Analysis:** A histogram was created to examine the frequency distribution of game titles across different global sales intervals.

Before generating the histogram, sales were aggregated for individual game titles across their available platforms.

This visualisation helps understand how frequently games fall within different sales ranges.

## 9. Interactive Dashboard & Slicer Implementation

To improve dashboard functionality and user experience, an interactive **Genre Slicer** was introduced.

The slicer allows users to filter the dashboard visualisations based on individual video game genres, making it easier to explore sales performance across different categories.

### 9.1 Genre Slicer

![Genre Slicer](Screenshots/Slicer.png)

The Genre Slicer is connected to the relevant PivotTables, allowing users to dynamically filter the associated PivotCharts.

Five out of the six dashboard visualisations respond to the slicer selection.

### 9.2 PivotTable Mirroring Technique

One of the challenges encountered during dashboard development was that Excel does not support creating standard PivotCharts directly from PivotTables for certain chart types, particularly Treemap and Histogram charts.

To overcome this limitation, I implemented a **PivotTable Mirroring Technique**.

The process involved:

1. Creating separate helper ranges within the workbook.
2. Referencing the relevant PivotTable cells using Excel formulas.
3. Linking the helper ranges to the Treemap and Histogram charts.
4. Using the `IF` function to suppress zero or empty values instead of displaying unnecessary entries.
5. Allowing the helper ranges to update automatically whenever the connected PivotTables were filtered using the Genre Slicer.

This approach allowed the Treemap and Histogram visualisations to respond dynamically to slicer selections without requiring them to be PivotCharts.

### 9.3 Dashboard Interactivity

By combining PivotTables, PivotCharts, Excel Slicers, and formula-linked helper ranges, the dashboard provides a more interactive way to explore video game sales data.

Users can select different genres from the slicer and observe changes across the five connected visualisations.

This implementation also demonstrates how Excel formulas can be used to extend the functionality of standard PivotTable-based dashboards.

## 10. Key Insights and Findings

The analysis provides a consolidated view of historical video game sales across geographical markets, gaming platforms, genres, and individual titles.

The six visualisations allow users to examine:

- Differences in global sales performance across gaming platforms.
- Changes in yearly video game sales.
- The relative contribution of individual geographical markets.
- The highest-selling video game titles.
- Sales distribution across different game genres.
- The frequency of games across different global sales intervals.

The KPI summary also highlights the overall regional and global sales figures represented in the dataset.

The interactive Genre Slicer further allows users to explore these patterns by filtering the visualisations according to individual game genres.

## 11. Conclusion

This project provided practical experience in using Microsoft Excel for data cleaning, aggregation, exploratory data analysis, and interactive visualisation.

By working with PivotTables, PivotCharts, Excel Slicers, and formula-linked helper ranges, I was able to transform a raw video game sales dataset into a structured and interactive analytical dashboard.

An important part of this project was overcoming the limitations of standard PivotCharts by implementing a PivotTable mirroring technique, allowing chart types such as Treemap and Histogram to respond to interactive filtering.

Overall, the project strengthened my understanding of data summarisation, analytical techniques, Excel formulas, interactive dashboard development, and presenting analytical results through visualisations.

---

**Project:** Activision Video Game Sales Analysis & Excel Dashboard  
**Tool:** Microsoft Excel  
**Domain:** Data Analytics  
**Dataset:** Kaggle – Video Game Sales  
**Key Features:** PivotTables, PivotCharts, Genre Slicer, Interactive Dashboard
