# 📈 Wharton Financial Modeling Capstone: Portfolio Optimization, Risk Analysis & CAPM Evaluation

A hands-on financial modeling project completed primarily in **Microsoft Excel**, applying historical return analysis, Modern Portfolio Theory, Efficient Frontier construction, Solver-based portfolio optimization, CAPM regression, and mixed-asset portfolio evaluation. A supporting PowerPoint presentation summarizes the mixed-asset portfolio and its comparison with Apple (AAPL).

[![Microsoft Excel](https://img.shields.io/badge/Microsoft-Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](https://www.microsoft.com/microsoft-365/excel)
[![Excel Solver](https://img.shields.io/badge/Excel-Solver-1F6E43?style=for-the-badge)](https://support.microsoft.com/excel)
[![Data Analysis ToolPak](https://img.shields.io/badge/Excel-Data%20Analysis%20ToolPak-217346?style=for-the-badge)](https://support.microsoft.com/office/load-the-analysis-toolpak-in-excel)
[![PowerPoint](https://img.shields.io/badge/Microsoft-PowerPoint-B7472A?style=for-the-badge&logo=microsoftpowerpoint&logoColor=white)](https://www.microsoft.com/microsoft-365/powerpoint)
[![Wharton](https://img.shields.io/badge/Wharton-Business%20%26%20Financial%20Modeling-0A4B78?style=for-the-badge)](https://www.coursera.org/specializations/wharton-business-financial-modeling)

> **Primary objective:** Use historical market data and Excel-based financial models to evaluate security-level risk and return, construct efficient portfolios, optimize asset allocations, measure market sensitivity through CAPM, and assess the diversification benefits of a $5 million bond-and-equity portfolio compared with a single-stock investment in AAPL.


---

<a name="project-work-completion"></a>
## 📅 Project Work & Completion Timeline

- **Project Execution & Completion:** September – October 2026
- **Work Completed:** Developed and completed Excel-based financial modelling and portfolio optimization exercises using historical stock data and Microsoft Excel workbooks. Performed return and risk analysis, calculated statistical measures, constructed covariance matrices, applied CAPM regression, developed Efficient Frontier models and used Excel Solver for minimum-variance, tangency and bond-equity portfolio optimization.
- **GitHub Publication:** September – October 2026. Organized and uploaded completed Excel workbooks, financial calculations, supporting datasets, modelling outputs and project documentation to this repository.

> **Historical Data Period:** 2010–2016 for the stock-market analysis. This is separate from the project work and completion period.


---

## 📑 Quick Navigation

- [Project at a Glance](#project-at-a-glance)
- [Project Overview](#project-overview)
- [Problem Statement & Business Questions](#problem-statement--business-questions)
- [Project Scope & Securities](#project-scope--securities)
- [Data Sources & Historical Datasets](#data-sources--historical-datasets)
- [Tools & Financial Modeling Techniques](#tools--financial-modeling-techniques)
- [Methodology](#methodology)
  - [Step 1: Historical Data & Daily Returns](#step-1--historical-data--daily-returns)
  - [Step 2: Summary Statistics](#step-2--summary-statistics)
  - [Step 3.1: MSFT–WFC Minimum Variance Portfolio](#step-31--msftwfc-minimum-variance-portfolio)
  - [Step 3.2: MSFT–WFC Tangency Portfolio](#step-32--msftwfc-tangency-portfolio)
  - [Step 3.3: Ten-Security Portfolio Optimization](#step-33--ten-security-portfolio-optimization)
  - [Step 4: CAPM Regression](#step-4--capm-regression-and-market-risk)
  - [Step 5: VBTLX–VFIAX Mixed-Asset Portfolio](#step-5--vbtlsxvfiax-mixed-asset-portfolio)
- [Key Results & Findings](#key-results--findings)
- [Excel Workbooks & PowerPoint Presentation](#excel-workbooks--powerpoint-presentation)
- [Historical Dataset Directory](#historical-dataset-directory)
- [Repository Structure](#repository-structure)
- [How to Review the Project](#how-to-review-the-project)
- [Scope, Assumptions & Limitations](#scope-assumptions--limitations)
- [Skills Demonstrated](#skills-demonstrated)
- [Conclusion](#conclusion)

---

<a name="project-at-a-glance"></a>
## 📌 Project at a Glance

| Area | Details |
|---|---|
| **Project** | Wharton Financial Modeling Capstone: Portfolio Optimization, Risk Analysis & CAPM Evaluation |
| **Program** | Wharton Business and Financial Modeling Specialization Capstone |
| **Project category** | Financial Modeling, Portfolio Management & Investment Risk Analysis |
| **Primary tool** | Microsoft Excel |
| **Optimization** | Excel Solver (GRG Nonlinear) |
| **Regression** | Excel Data Analysis ToolPak |
| **Presentation** | Microsoft PowerPoint |
| **Equity universe** | 10 publicly traded companies |
| **Market benchmark** | Dow Jones Industrial Average (DJI) |
| **Mixed-asset portfolio** | VBTLX and VFIAX |
| **Investment amount modeled** | $5,000,000 |
| **Historical stock data** | Daily prices covering 2010–2016, as described in the project report |
| **Fund data** | Monthly VBTLX and VFIAX returns, January 2012–July 2016 |
| **AAPL comparison** | Monthly portfolio and AAPL returns, January–July 2016 |
| **Main deliverables** | Three Excel modeling workbooks, one PowerPoint presentation, and historical market-data workbooks |

---

<a name="project-overview"></a>
## 📖 Project Overview

This project applies financial modeling concepts to historical market data to understand how investment returns, volatility, market exposure, and diversification affect portfolio performance.

The work begins with daily price and adjusted-price data for ten companies and the Dow Jones Industrial Average. Daily returns are calculated in Excel, followed by summary statistics such as mean return, standard deviation, minimum return, maximum return, and Sharpe Ratio.

The analysis then moves from individual securities to portfolio construction. Microsoft (MSFT) and Wells Fargo (WFC) are used to build an Efficient Frontier and identify both a Minimum Variance Portfolio and an Optimal Risky (Tangency) Portfolio. The optimization is expanded to ten securities, with separate Solver runs for unconstrained and long-only allocations.

A CAPM regression evaluates each stock's relationship with the DJI benchmark using Alpha, Beta, and R-squared. Finally, the project constructs a $5 million mixed-asset portfolio using the Vanguard Total Bond Market Index Fund (VBTLX) and Vanguard 500 Index Fund (VFIAX), optimizes its allocation, calculates monthly portfolio growth, and compares its monthly returns with AAPL.

The analysis and calculations were carried out in **Excel**. PowerPoint was used to present the mixed-asset portfolio results and the comparison with AAPL.

---

<a name="problem-statement--business-questions"></a>
## 🎯 Problem Statement & Business Questions

Investors need to balance potential returns against investment risk. A security with a high historical return may also experience greater volatility, while a portfolio combining assets with different return patterns may offer a more balanced risk profile.

This project addressed the following questions:

1. **Historical performance:** How did the selected stocks perform based on daily returns, volatility, and risk-adjusted return measures?
2. **Efficient allocation:** What combination of MSFT and WFC produced the lowest portfolio variance, and what combination maximized the Sharpe Ratio?
3. **Multi-stock optimization:** How did portfolio efficiency change when Solver was allowed to use short positions compared with a long-only constraint?
4. **Market sensitivity:** How strongly did each stock respond to DJI market movements, as measured by CAPM Beta and R-squared?
5. **Asset-class diversification:** What allocation between a bond fund and an equity fund maximized the Sharpe Ratio for the modeled $5 million portfolio?
6. **Single-stock comparison:** How did the mixed-asset portfolio's monthly return pattern compare with AAPL during January–July 2016?

---

<a name="project-scope--securities"></a>
## 🧭 Project Scope & Securities

### Equity securities

The ten-company investment universe used for the portfolio and CAPM analysis was:

| Company | Ticker | Role in the project |
|---|---|---|
| Apple | AAPL | Individual-stock analysis and single-stock comparison |
| Microsoft | MSFT | Two-stock optimization and multi-stock portfolio |
| Wells Fargo | WFC | Two-stock optimization and multi-stock portfolio |
| The Walt Disney Company | DIS | Individual-stock and multi-stock analysis |
| ConocoPhillips | COP | Individual-stock and multi-stock analysis |
| Exxon Mobil | XOM | Individual-stock and multi-stock analysis |
| Google | GOOG | Individual-stock and multi-stock analysis |
| Baidu | BIDU | Individual-stock and multi-stock analysis |
| Tesla | TSLA | Individual-stock and multi-stock analysis |
| Tata Motors | TTM | Individual-stock and multi-stock analysis |

The **Dow Jones Industrial Average (DJI)** was included separately as the market benchmark for comparing stock returns and conducting CAPM regression. It was not one of the ten individual stocks in the optimized equity portfolio.

### Mixed-asset securities

| Fund | Asset type | Description in the project |
|---|---|---|
| VBTLX | Fixed income | Vanguard Total Bond Market Index Fund |
| VFIAX | Equity | Vanguard 500 Index Fund |

---

<a name="data-sources--historical-datasets"></a>
## 🗂️ Data Sources & Historical Datasets

The project used the historical stock data repository provided with the Wharton capstone course and monthly fund return data collected from Morningstar.

- **Wharton course data:** [Historical Stock Data – Course Supplement](https://www.coursera.org/learn/wharton-business-financial-modeling-capstone/supplement/AjQt0/historical-stock-data)
- **Morningstar:** [Morningstar website](https://www.morningstar.com/) — source identified in the project documentation for VBTLX and VFIAX monthly return data.

### Historical stock dataset folder

All twelve source workbooks shown in the repository are linked below. Each link opens the corresponding workbook inside the **Historical Stocks & Market Index Data (Dataset)** folder.

| Historical dataset | Repository workbook |
|---|---|
| Apple daily prices | [Apple (AAPL).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Apple%20%28AAPL%29.xlsx) |
| Apple monthly prices | [Apple (AAPL)_MONTHLY.xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Apple%20%28AAPL%29_MONTHLY.xlsx) |
| Baidu daily prices | [Baidu (BIDU).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Baidu%20%28BIDU%29.xlsx) |
| ConocoPhillips daily prices | [ConocoPhillips (COP).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/ConocoPhillips%20%28COP%29.xlsx) |
| Disney daily prices | [Disney (DIS).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Disney%20%28DIS%29.xlsx) |
| Dow Jones market index | [Dow Jones Index (DJI).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Dow%20Jones%20Index%20%28DJI%29.xlsx) |
| Exxon Mobil daily prices | [Exxon Mobil (XOM).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Exxon%20Mobil%20%28XOM%29.xlsx) |
| Google daily prices | [Google (GOOG).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Google%20%28GOOG%29.xlsx) |
| Microsoft daily prices | [Microsoft (MSFT).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Microsoft%20%28MSFT%29.xlsx) |
| Tata Motors daily prices | [Tata Motors (TTM).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Tata%20Motors%20%28TTM%29.xlsx) |
| Tesla daily prices | [Tesla (TSLA).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Tesla%20%28TSLA%29.xlsx) |
| Wells Fargo daily prices | [Wells Fargo (WFC).xlsx](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/Wells%20Fargo%20%28WFC%29.xlsx) |

**Data coverage documented in the report:** daily stock-price files mainly cover 2010–2016; the AAPL monthly workbook covers 2015–2016; and VBTLX/VFIAX monthly fund returns cover January 2012–July 2016.

---

<a name="tools--financial-modeling-techniques"></a>
## 🛠️ Tools & Financial Modeling Techniques

| Tool / technique | How it was used |
|---|---|
| **Microsoft Excel** | Historical price review, daily return calculations, statistical measures, portfolio formulas, covariance calculations, portfolio performance, and financial modeling |
| **Excel Solver** | Minimum variance and Sharpe Ratio optimization for two-stock, ten-stock, and mixed-asset portfolios |
| **Data Analysis ToolPak** | Regression analysis for CAPM Alpha, Beta, R-squared, and market sensitivity |
| **Microsoft PowerPoint** | Presentation of mixed-asset portfolio allocation, performance, and comparison with AAPL |
| **Morningstar historical fund returns** | Monthly return inputs for VBTLX and VFIAX |
| **Wharton course historical stock data** | Daily stock and DJI market-index price inputs |

### Financial concepts applied

- Historical daily returns using Close and Adjusted Close prices
- Mean return, variance, standard deviation, minimum return, and maximum return
- Sharpe Ratio and risk-adjusted performance
- Covariance and covariance matrix analysis
- Modern Portfolio Theory and diversification
- Efficient Frontier construction
- Minimum Variance Portfolio
- Optimal Risky (Tangency) Portfolio
- Constrained long-only and unconstrained portfolio optimization
- Capital Asset Pricing Model (CAPM) regression
- Mixed-asset allocation and monthly portfolio growth

---

<a name="methodology"></a>
## 📊 Methodology

The project followed five main stages, moving from individual security analysis to portfolio construction, market-risk evaluation, and mixed-asset performance comparison.

<a name="step-1--historical-data--daily-returns"></a>
### Step 1 — Historical Data & Daily Returns

**Objective:** Prepare consistent daily return series for the ten individual stocks and the DJI market benchmark.

The original workbooks contained daily price fields, including `Close` and `Adj Close`. Two return columns were added in Excel:

- **Close Return (Column H):** `(E3-E2)/E2`
- **Adjusted Close Return (Column I):** `(G3-G2)/G2`

The formulas were filled down using Excel AutoFill for each stock and the DJI workbook. Adjusted Close returns were then used for the main statistical analysis and portfolio inputs because adjusted prices account for corporate actions such as dividends and stock splits.

**Daily return formula**

```math
R_t = \frac{P_t - P_{t-1}}{P_{t-1}}
```

Where $P_t$ is the current day's price and $P_{t-1}$ is the previous trading day's price.

<a name="step-2--summary-statistics"></a>
### Step 2 — Summary Statistics

**Objective:** Compare the historical return, volatility, and risk-adjusted performance of the ten stocks and the DJI benchmark.

The report calculates the following measures from the Adjusted Close Return series:

| Measure | Excel formula used | Purpose |
|---|---|---|
| Mean Return | `=AVERAGE(range)` | Average daily return |
| Standard Deviation | `=STDEV.S(range)` | Sample volatility of daily returns |
| Minimum Return | `=MIN(range)` | Lowest observed daily return |
| Maximum Return | `=MAX(range)` | Highest observed daily return |
| Sharpe Ratio | `=AVERAGE(range)/STDEV.S(range)` | Return relative to volatility, with the risk-free rate assumed to be zero in this analysis |

The calculations were repeated across all ten stocks and the DJI index. The results helped distinguish securities with higher average returns from those with stronger risk-adjusted performance.

<a name="step-31--msftwfc-minimum-variance-portfolio"></a>
### Step 3.1 — MSFT–WFC Minimum Variance Portfolio

**Objective:** Find the allocation between Microsoft and Wells Fargo that minimized portfolio variance while keeping the total allocation at 100%.

The workbook tested MSFT/WFC combinations in 5-percentage-point intervals, from 0%/100% through 100%/0%. For each combination, portfolio return, variance, and standard deviation were calculated. The resulting risk-return combinations were plotted as an Efficient Frontier.

**Two-asset portfolio formulas**

**1. Portfolio Return**

```math
R_p = w_1R_1 + w_2R_2
```

**2. Portfolio Variance**

```math
\sigma_p^2 = w_1^2\sigma_1^2 + w_2^2\sigma_2^2 + 2w_1w_2\sigma_{12}
```

Where σ₁₂ represents the covariance between the returns of the two assets.

**3. Portfolio Standard Deviation**

```math
\sigma_p = \sqrt{\sigma_p^2}
```

The initial 5% interval comparison indicated an approximate minimum-variance allocation of 55% MSFT and 45% WFC. Excel Solver was then used to refine the weights.

**Exact Solver result documented in the report:**

| Metric | Result |
|---|---:|
| MSFT weight | **55.3%** |
| WFC weight | **44.7%** |
| Total portfolio weight | 100% |
| Minimum portfolio variance | **0.000172291** |

Solver minimized the portfolio variance with the two stock weights as changing cells and the total-weight constraint set to 1.

<a name="step-32--msftwfc-tangency-portfolio"></a>
### Step 3.2 — MSFT–WFC Tangency Portfolio

**Objective:** Identify the MSFT–WFC combination with the highest Sharpe Ratio rather than the lowest possible variance.

The project used Excel formulas to calculate portfolio mean return, variance, standard deviation, and Sharpe Ratio. Excel Solver then maximized the Sharpe Ratio using the two portfolio weights as changing cells, with the total allocation constrained to 100%. The risk-free rate was assumed to be zero for this calculation.

```math
\text{Sharpe Ratio} = \frac{\text{Portfolio Mean Return}}{\text{Portfolio Standard Deviation}}
```

**Optimized Tangency Portfolio results:**

| Metric | Result |
|---|---:|
| MSFT weight | **68%** |
| WFC weight | **32%** |
| Portfolio mean return | 0.000708229 |
| Portfolio variance | 0.000176149 |
| Portfolio standard deviation | 0.013272096 |
| Portfolio Sharpe Ratio | **0.053362255** |

This allocation produced the highest Sharpe Ratio among the tested MSFT–WFC combinations in the documented analysis.

<a name="step-33--ten-security-portfolio-optimization"></a>
### Step 3.3 — Ten-Security Portfolio Optimization

**Objective:** Expand the optimization from two stocks to all ten securities and compare the impact of allowing short selling with a long-only allocation rule.

The Excel model calculated mean return and standard deviation for each stock, derived individual variances, and created a 10-by-10 covariance matrix using the Adjusted Close Return series. The portfolio mean return was calculated using `SUMPRODUCT`, while portfolio variance was calculated using a matrix formula with `MMULT` and the transposed portfolio weights.

**Solver configuration documented in the report:**

- Objective: Maximize the portfolio Sharpe Ratio
- Changing cells: The ten stock weights
- Main allocation constraint: Sum of portfolio weights = 1
- Solving method: GRG Nonlinear
- Two scenarios: unconstrained (short selling allowed) and constrained long-only (all weights greater than or equal to zero)

**Optimization comparison**

| Portfolio metric | Unconstrained (short selling allowed) | Long-only (no short selling) |
|---|---:|---:|
| Portfolio mean return | 0.001147494 | 0.001058612 |
| Portfolio variance | 0.000170083 | 0.000158116 |
| Portfolio standard deviation | 0.013041594 | 0.012574433 |
| Sharpe Ratio | **0.087987283** | 0.084187618 |
| Weight restrictions | Negative weights permitted | Each weight ≥ 0 |

The unconstrained solution produced the higher Sharpe Ratio, while the long-only solution had the lower portfolio variance and standard deviation. The comparison illustrates the trade-off between a theoretically more flexible short-selling solution and a long-only allocation that avoids negative stock weights.

<a name="step-4--capm-regression-and-market-risk"></a>
### Step 4 — CAPM Regression & Market Risk

**Objective:** Measure the relationship between each stock's Adjusted Close Return and the DJI market return using regression analysis in Excel.

For each company, the stock return was used as the dependent variable and the DJI Adjusted Close Return as the independent variable. The regression was run through:

`Data → Data Analysis → Regression`

The project used the regression output to interpret:

- **Alpha (Intercept):** The regression intercept, used in the report as the stock's abnormal/excess return measure.
- **Beta (X Variable 1):** The stock's sensitivity to market returns.
- **R-squared:** The proportion of variation in stock returns explained by the DJI return series.

```math
R_i = \alpha + \beta R_m + \epsilon
```

**CAPM results recorded in the report**

| Stock | Alpha (Intercept) | Beta | R-squared |
|---|---:|---:|---:|
| MSFT | 0.000284484 | 1.04348973 | 0.411605 |
| WFC | 0.000031819 | 1.33970828 | 0.608544 |
| AAPL | 0.000440396 | 0.90008643 | 0.246508 |
| BIDU | 0.000315656 | 1.31220631 | 0.229760 |
| COP | -0.000115077 | 1.16859588 | 0.403357 |
| DIS | 0.000397109 | 1.12957069 | 0.561489 |
| GOOG | 0.000447165 | 0.97271781 | 0.306837 |
| TSLA | 0.001478992 | 1.23912394 | 0.108842 |
| TTM | 0.000153272 | **1.49276075** | 0.299924 |
| XOM | 0.000061425 | 1.01514061 | 0.596363 |

**Main observations from the CAPM analysis:**

- TTM had the highest Beta (1.4928), indicating the greatest market sensitivity among the ten securities in this regression.
- AAPL had a Beta below 1 (0.9001), indicating lower sensitivity to DJI movements than the benchmark.
- TSLA recorded the highest Alpha (0.001478992) in the documented results.
- WFC had the highest R-squared (0.608544), meaning its return variation had the strongest statistical fit with the DJI return series among the stocks examined.

<a name="step-5--vbtlsxvfiax-mixed-asset-portfolio"></a>
### Step 5 — VBTLX–VFIAX Mixed-Asset Portfolio

**Objective:** Optimize a hypothetical **$5 million** portfolio invested in a bond fund and an equity fund, then evaluate its monthly performance against AAPL.

#### 5.1 Data preparation and fund statistics

Monthly historical return data for VBTLX and VFIAX was collected from Morningstar for January 2012–July 2016. The source values were in percentage format, so they were converted to decimal returns in Excel by dividing by 100 before calculating portfolio statistics.

The project calculated mean return, standard deviation, covariance, and Sharpe Ratio for both funds.

| Fund | Mean monthly return | Standard deviation | Sharpe Ratio |
|---|---:|---:|---:|
| VBTLX | 0.001704167 | 0.008022052 | 0.212435259 |
| VFIAX | 0.012379167 | 0.029942625 | 0.413429567 |

The covariance between the two fund return series was **-0.000017424**, a slightly negative value in the selected period.

#### 5.2 Solver optimization and $5 million allocation

Excel Solver was configured to maximize the portfolio Sharpe Ratio using the VBTLX and VFIAX weights as changing cells. The constraints kept both weights non-negative and required their sum to equal 1. The GRG Nonlinear solving method was used.

**Optimized allocation**

| Fund | Solver weight | Dollar allocation |
|---|---:|---:|
| VBTLX | **68%** | **$3,392,294** |
| VFIAX | **32%** | **$1,607,706** |
| **Total** | **100%** | **$5,000,000** |

**Optimized portfolio metrics recorded in the report**

| Metric | Result |
|---|---:|
| Portfolio mean return | 0.00513662 |
| Portfolio variance | 0.00011471 |
| Portfolio standard deviation | 0.01071048 |
| Portfolio Sharpe Ratio | **0.47958824** |

The optimized portfolio Sharpe Ratio was higher than the individual Sharpe Ratios reported for both VBTLX and VFIAX.

#### 5.3 Monthly portfolio return and growth

Using the Solver-adjusted weights, monthly portfolio returns were calculated from January through July 2016:

| Month | Portfolio return | Portfolio value shown in report |
|---|---:|---:|
| January 2016 | -0.62% | $4,968,946 |
| February 2016 | 0.41% | $4,989,296 |
| March 2016 | 2.82% | $5,130,223 |
| April 2016 | 0.39% | $5,150,231 |
| May 2016 | 0.59% | $5,180,573 |
| June 2016 | 1.40% | $5,253,091 |
| July 2016 | 1.62% | $5,338,415 |

Portfolio values were updated through monthly compounding using the previous month's value and the current month's portfolio return. The reported value increased from approximately **$4.97 million in January to $5.34 million in July 2016**.

#### 5.4 Portfolio vs AAPL comparison

The optimized portfolio's monthly returns were compared with AAPL monthly returns for January–July 2016. The report highlights two contrasting AAPL movements:

- AAPL returned **+12.72% in February 2016**.
- AAPL returned **-13.99% in March 2016**.

By comparison, the mixed-asset portfolio's monthly returns ranged approximately from **-0.62% to +2.82%** over the same period. The line chart in the project report shows the portfolio return series following a smoother pattern, while AAPL displayed substantially larger monthly movements.

---

<a name="key-results--findings"></a>
## 📈 Key Results & Findings

| Analysis | Key result | What it indicates |
|---|---|---|
| Individual stock returns | TSLA had the highest average daily return (0.002028144) and the highest standard deviation (0.03420672) in the report's comparison table. | Higher historical return was accompanied by higher volatility. |
| Individual-stock Sharpe Ratio | DIS recorded the strongest Sharpe Ratio (0.06538793) among the securities in the summary table. | The highest average return did not necessarily mean the strongest return per unit of volatility. |
| MSFT–WFC minimum variance | Solver allocation: 55.3% MSFT / 44.7% WFC; variance: 0.000172291. | A combined allocation reduced variance relative to the two individual holdings in the tested model. |
| MSFT–WFC tangency portfolio | 68% MSFT / 32% WFC; Sharpe Ratio: 0.053362255. | This was the highest-Sharpe allocation in the two-stock analysis. |
| Ten-stock optimization | Unconstrained Sharpe Ratio: 0.087987283; long-only Sharpe Ratio: 0.084187618. | Allowing short selling increased the modeled Sharpe Ratio, while the long-only portfolio had lower standard deviation. |
| CAPM regression | TTM had the highest Beta (1.4928); AAPL had Beta below 1; WFC had the highest R-squared (0.608544). | The securities differed in sensitivity and degree of relationship with the DJI benchmark. |
| $5 million mixed-asset portfolio | 68% VBTLX / 32% VFIAX; Sharpe Ratio: 0.47958824. | The optimized bond-equity combination had a higher reported Sharpe Ratio than either fund individually. |
| Portfolio vs AAPL | Portfolio value reached approximately $5.34 million by July 2016; AAPL monthly returns showed larger swings. | The mixed-asset portfolio displayed a more stable monthly return pattern over the comparison period. |

### Main takeaways

1. **Return and risk should be assessed together.** TSLA had the highest average daily return in the historical comparison, but it also had the highest standard deviation.
2. **Diversification changed the portfolio risk profile.** The MSFT–WFC Efficient Frontier and the mixed-asset model showed how combining assets can change portfolio variance and return characteristics.
3. **Optimization objectives matter.** The Minimum Variance Portfolio minimized variance, while the Tangency Portfolio maximized the Sharpe Ratio; these are different portfolio objectives and produced different weights.
4. **Constraints affect the optimized solution.** The unconstrained ten-stock portfolio had a higher Sharpe Ratio, while the long-only portfolio had lower standard deviation and avoided short positions.
5. **Market sensitivity differs across stocks.** CAPM Beta and R-squared helped compare market exposure and the strength of the relationship with DJI.
6. **The mixed-asset portfolio was smoother than AAPL over the selected comparison period.** The report's January–July 2016 comparison showed more moderate portfolio movements than the single-stock return series.

---

<a name="excel-workbooks--powerpoint-presentation"></a>
## 📁 Excel Workbooks & PowerPoint Presentation

The following links open the actual workbooks and presentation in the repository's **Financial Portfolio Models & Presentation** folder.

| Deliverable | What it contains | Open file |
|---|---|---|
| **Steps 3.1 & 3.2 – Portfolio Optimization** | MSFT–WFC portfolio combinations, Minimum Variance Portfolio, Efficient Frontier, Solver-based minimum-variance and tangency portfolio calculations. | [STEP 3.1 & 3.2 - Portfolio Optimization - Minimum Variance & Optimal Risky Portfolio.xlsx](./Financial%20Portfolio%20Models%20%26%20Presentation/STEP%203.1%20%26%203.2%20-%20Portfolio%20Optimization%20-%20Minimum%20Variance%20%26%20Optimal%20Risky%20Portfolio.xlsx) |
| **Step 3.3 – Multi-Stock Optimization** | Ten-security covariance matrix and Solver optimization under unconstrained and long-only conditions. | [STEP 3.3 - Multi-Stock Portfolio Optimization.xlsx](./Financial%20Portfolio%20Models%20%26%20Presentation/STEP%203.3%20-%20Multi-Stock%20Portfolio%20Optimization.xlsx) |
| **Step 5 – Mixed-Asset Portfolio** | VBTLX and VFIAX monthly return calculations, fund statistics, Solver allocation, $5 million investment allocation, portfolio return and growth calculations. | [STEP 5 - Mixed Asset Portfolio Analysis (VBTLX & VFIAX).xlsx](./Financial%20Portfolio%20Models%20%26%20Presentation/STEP%205%20-%20Mixed%20Asset%20Portfolio%20Analysis%20%28VBTLX%20%26%20VFIAX%29.xlsx) |
| **PowerPoint presentation** | Mixed Asset Portfolio vs AAPL Stock Analysis, including allocation and performance comparison. | [Mixed Asset Portfolio vs AAPL Stock Analysis.pptx](./Financial%20Portfolio%20Models%20%26%20Presentation/Mixed%20Asset%20Portfolio%20vs%20AAPL%20Stock%20Analysis.pptx) |

### Supporting documentation

The full project walkthrough is also maintained as a PDF in the repository root: [Wharton Business & Financial Modeling Capstone Project Documentation Report.pdf](./Wharton%20Business%20%26%20Financial%20Modeling%20Capstone%20Project%20Documentation%20Report.pdf).

---

<a name="historical-dataset-directory"></a>
## 🗃️ Historical Dataset Directory

To open the complete dataset folder, use this link:

**[Open Historical Stocks & Market Index Data (Dataset)](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/)**

The individual source workbooks are also linked in the [Data Sources & Historical Datasets](#data-sources--historical-datasets) section above. The directory contains the ten company daily-price workbooks, the DJI benchmark workbook, and a separate AAPL monthly-price workbook.

---

<a name="repository-structure"></a>
## 🧱 Repository Structure

The repository is organized into two main folders so that the original historical inputs remain separate from the completed financial models and presentation.

```text
wharton-financial-modeling-portfolio-optimization-capstone-project/
│
├── Financial Portfolio Models & Presentation/
│   ├── Mixed Asset Portfolio vs AAPL Stock Analysis.pptx
│   ├── STEP 3.1 & 3.2 - Portfolio Optimization - Minimum Variance & Optimal Risky Portfolio.xlsx
│   ├── STEP 3.3 - Multi-Stock Portfolio Optimization.xlsx
│   └── STEP 5 - Mixed Asset Portfolio Analysis (VBTLX & VFIAX).xlsx
│
├── Historical Stocks & Market Index Data (Dataset)/
│   ├── Apple (AAPL).xlsx
│   ├── Apple (AAPL)_MONTHLY.xlsx
│   ├── Baidu (BIDU).xlsx
│   ├── ConocoPhillips (COP).xlsx
│   ├── Disney (DIS).xlsx
│   ├── Dow Jones Index (DJI).xlsx
│   ├── Exxon Mobil (XOM).xlsx
│   ├── Google (GOOG).xlsx
│   ├── Microsoft (MSFT).xlsx
│   ├── Tata Motors (TTM).xlsx
│   ├── Tesla (TSLA).xlsx
│   └── Wells Fargo (WFC).xlsx
│
├── Wharton Business & Financial Modeling Capstone Project Documentation Report.pdf
└── README.md
```

### Direct folder access

- [Financial Portfolio Models & Presentation](./Financial%20Portfolio%20Models%20%26%20Presentation/)
- [Historical Stocks & Market Index Data (Dataset)](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/)

---

<a name="how-to-review-the-project"></a>
## 🔍 How to Review the Project

No programming setup is required to review the deliverables. The calculations and optimization models are provided in Excel workbooks.

1. **Start with the project overview:** Read this README to understand the objectives, methodology, and reported results. The [project documentation report (PDF)](./Wharton%20Business%20%26%20Financial%20Modeling%20Capstone%20Project%20Documentation%20Report.pdf) provides the detailed step-by-step walkthrough and supporting screenshots.
2. **Review the historical inputs:** Open the [Historical Stocks & Market Index Data (Dataset)](./Historical%20Stocks%20%26%20Market%20Index%20Data%20%28Dataset%29/) folder and select the required stock or market-index workbook.
3. **Inspect the two-stock models:** Open the [Steps 3.1 & 3.2 workbook](./Financial%20Portfolio%20Models%20%26%20Presentation/STEP%203.1%20%26%203.2%20-%20Portfolio%20Optimization%20-%20Minimum%20Variance%20%26%20Optimal%20Risky%20Portfolio.xlsx) to review the Efficient Frontier, minimum-variance allocation, and tangency portfolio.
4. **Review the ten-stock model:** Open the [Step 3.3 workbook](./Financial%20Portfolio%20Models%20%26%20Presentation/STEP%203.3%20-%20Multi-Stock%20Portfolio%20Optimization.xlsx) to inspect the covariance matrix and the two Solver scenarios.
5. **Review the mixed-asset model:** Open the [Step 5 workbook](./Financial%20Portfolio%20Models%20%26%20Presentation/STEP%205%20-%20Mixed%20Asset%20Portfolio%20Analysis%20%28VBTLX%20%26%20VFIAX%29.xlsx) to follow the $5 million allocation and monthly return calculations.
6. **View the presentation:** Open [Mixed Asset Portfolio vs AAPL Stock Analysis.pptx](./Financial%20Portfolio%20Models%20%26%20Presentation/Mixed%20Asset%20Portfolio%20vs%20AAPL%20Stock%20Analysis.pptx) for the presentation-oriented summary.

For recalculation or modification, use a desktop version of Microsoft Excel with the **Solver Add-in** and **Analysis ToolPak** enabled. The report documents Solver's GRG Nonlinear method and Excel's Regression tool.

---

<a name="scope-assumptions--limitations"></a>
## ⚠️ Scope, Assumptions & Limitations

- **Historical analysis:** The findings are based on the historical periods described in the project report. They should not be interpreted as forecasts of future returns.
- **Risk-free rate:** A risk-free rate of zero was assumed for the stock summary-statistic Sharpe Ratio and the MSFT–WFC tangency calculation, as documented in the report.
- **Return frequency:** The stock-level analysis uses daily returns, while the VBTLX/VFIAX and AAPL comparison uses monthly returns. The reported figures are presented in their original periodic form; the report does not document a common annualization step for every metric.
- **Benchmark choice:** CAPM regression used the DJI return series as the market benchmark. The resulting Alpha, Beta, and R-squared values are specific to that benchmark and historical sample.
- **Optimization constraints:** The unconstrained ten-stock model permits short positions, while the long-only and mixed-asset Solver models restrict weights to non-negative values. These different constraints produce different optimization outcomes.
- **Implementation costs:** The report does not document transaction costs, taxes, or a periodic rebalancing strategy. These factors would need to be considered before translating a model allocation into a live investment strategy.
- **Not investment advice:** This is an educational financial modeling project based on historical data, not a recommendation to buy or sell any security or fund.

---

<a name="skills-demonstrated"></a>
## 💡 Skills Demonstrated

- **Financial modeling in Excel:** Building formulas and linked calculations for return, risk, portfolio, and asset-allocation analysis.
- **Portfolio construction:** Applying mean-variance concepts, Efficient Frontier analysis, and diversification principles.
- **Portfolio optimization:** Configuring Excel Solver objectives, changing cells, constraints, and GRG Nonlinear optimization.
- **Risk and return measurement:** Calculating mean return, variance, standard deviation, covariance, and Sharpe Ratio.
- **CAPM regression:** Interpreting Alpha, Beta, R-squared, and market sensitivity using the Data Analysis ToolPak.
- **Scenario comparison:** Evaluating unconstrained versus long-only portfolios and mixed-asset versus single-stock performance.
- **Financial communication:** Presenting investment allocation and portfolio performance findings through PowerPoint.

---

<a name="author"></a>
## 👤 Author & Contact

**Abhijeet Singh**

Financial Modeling | Portfolio Optimization | Regression Analysis | CAPM | Microsoft Excel | Excel Solver | PowerPoint | Data Analysis ToolPak | Risk Analysis

- **Professional Portfolio:** [View Portfolio](https://overjoyed-rifle-e18.notion.site/Professional-PORTFOLIO-98290254d3fb83668b1f0131ebc430a1?pvs=74)
- **Email:** [abhijeetsingh7564256@gmail.com](mailto:abhijeetsingh7564256@gmail.com)

---


<a name="conclusion"></a>
## ✅ Conclusion

This capstone brought together historical security analysis, portfolio theory, Solver optimization, CAPM regression, and mixed-asset portfolio evaluation in an Excel-based financial modeling workflow.

The project demonstrated that the portfolio with the highest expected return is not necessarily the one with the best risk-adjusted performance. It also showed that portfolio weights, covariance between assets, and optimization constraints can materially affect the final allocation. In the mixed-asset case, the optimized VBTLX–VFIAX allocation produced a smoother monthly return pattern than AAPL over the selected January–July 2016 comparison period.

The completed Excel workbooks and PowerPoint presentation provide the supporting calculations and outputs for the analysis.

---

**Project:** Wharton Business & Financial Modeling Specialization Capstone  
**Focus:** Financial Modeling | Portfolio Optimization | Risk Analysis | CAPM | Asset Allocation  
**Primary tools:** Microsoft Excel, Excel Solver, Data Analysis ToolPak, Microsoft PowerPoint
