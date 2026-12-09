# 📈 Wharton Financial Modeling Capstone: Portfolio Optimization, Risk Analysis & CAPM Evaluation

> **Wharton Business and Financial Modeling Specialization Capstone:** An end-to-end quantitative financial modeling and portfolio optimization project built entirely in **Microsoft Excel** to evaluate **historical equity returns, Markowitz Efficient Frontier dynamics, Sharpe Ratio optimization, CAPM market risk (Alpha & Beta), and multi-asset diversification** across 10 publicly traded companies, the Dow Jones Industrial Average (`DJI`), Vanguard index funds (`VBTLX` & `VFIAX`), and single-stock Apple (`AAPL`) exposure.

[![Microsoft Excel](https://img.shields.io/badge/Microsoft-Excel-217346?logo=microsoftexcel&logoColor=white)](https://www.microsoft.com/en-us/microsoft-365/excel)
[![Excel Solver](https://img.shields.io/badge/Optimization-Excel%20Solver-1D6F42?logo=microsoftexcel&logoColor=white)](https://support.microsoft.com/en-us/excel)
[![Data Analysis ToolPak](https://img.shields.io/badge/CAPM-Data%20Analysis%20ToolPak-2E7D32)](https://support.microsoft.com/en-us/excel)
[![Financial Modeling](https://img.shields.io/badge/Domain-Portfolio%20Optimization%20%26%20CAPM-0A66C2)](https://www.coursera.org/specializations/wharton-business-financial-modeling)
[![PowerPoint](https://img.shields.io/badge/Presentation-PowerPoint-B7472A?logo=microsoftpowerpoint&logoColor=white)](https://www.microsoft.com/en-us/microsoft-365/powerpoint)
[![Project](https://img.shields.io/badge/Capstone-Wharton%20Business%20%26%20Financial%20Modeling-002D72)](https://www.coursera.org/learn/wharton-business-financial-modeling-capstone)

> **Primary objective:** Transform 12 historical market datasets and Morningstar mutual fund return series into dynamic Excel optimization models—constructing **Minimum Variance**, **Optimal Risky (Tangency)**, **10-Security Unconstrained & Long-Only**, **CAPM Regression**, and **$5 Million Mixed-Asset (`VBTLX` & `VFIAX`)** models—and demonstrate empirically how diversification improves risk-adjusted performance over concentrated single-stock investing (`AAPL`).

---

## 🧭 Quick Navigation

[Project at a Glance](#project-at-a-glance) · [Overview](#overview) · [Problem Statement](#problem-statement) · [Core Financial Questions](#core-financial-questions) · [Datasets](#datasets) · [Tools & Excel Techniques](#tools-and-excel-techniques) · [Methodology](#methodology) · [Quantitative Outputs & Results](#quantitative-outputs-and-results) · [Key Insights](#key-insights) · [Investment Recommendations](#investment-recommendations) · [Results & Business Impact](#results-and-business-impact) · [How to Explore](#how-to-explore) · [Repository Structure](#repository-structure) · [Limitations](#limitations) · [Future Work](#future-work)

---

<a name="project-at-a-glance"></a>
## 📌 Project at a Glance

| Area | Details |
|---|---|
| **Project Type** | Wharton Business and Financial Modeling Capstone Project |
| **Business Domain** | Corporate Finance, Quantitative Portfolio Management & Risk Analysis |
| **Core Frameworks** | Modern Portfolio Theory (Markowitz Mean-Variance Optimization), Sharpe Ratio & CAPM |
| **Securities Analyzed** | 10 publicly traded companies (`AAPL`, `MSFT`, `WFC`, `DIS`, `COP`, `XOM`, `GOOG`, `BIDU`, `TSLA`, `TTM`) + `DJI` market benchmark |
| **Mixed-Asset Funds** | Vanguard Total Bond Market Index (`VBTLX`) & Vanguard 500 Index (`VFIAX`) — **$5,000,000** portfolio |
| **Data Coverage** | Daily equity & `DJI` prices (**2010–2016**); Monthly `AAPL` (**2015–2016**); Monthly `VBTLX` & `VFIAX` (**Jan 2012 – Jul 2016**) |
| **Primary Modeling Platform** | Microsoft Excel & Advanced Excel (Matrix Algebra, Statistical Functions) |
| **Excel Add-ins Used** | **Excel Solver (GRG Nonlinear)** & **Data Analysis ToolPak (Regression)** |
| **Presentation Tool** | Microsoft PowerPoint |
| **Core Analytical Modules** | Return & Summary Statistics, `MSFT–WFC` Efficient Frontier, 10-Stock Covariance Optimization, CAPM Regression, and `$5M` Mixed-Asset vs. `AAPL` Analysis |
| **Final Deliverables** | Three Excel financial modeling workbooks, 12 market data workbooks, an executive PowerPoint deck, and a 31-page documentation report (PDF) |

---

<a name="overview"></a>
## 📖 Overview

Investors and portfolio managers constantly face the trade-off between maximizing returns and controlling portfolio volatility. Evaluating individual equities in isolation overlooks how asset co-movements (covariance) and cross-asset diversification reshape overall risk-adjusted performance.

As part of the **Wharton Business and Financial Modeling Capstone Project**, I built a complete suite of financial models in **Microsoft Excel** to evaluate historical market data across 10 major equities, the **Dow Jones Industrial Average (`DJI`)**, and two Vanguard index funds (`VBTLX` and `VFIAX`).

The analysis progresses through five structured stages: historical return and summary statistics evaluation, two-stock (`MSFT` & `WFC`) Efficient Frontier and Solver optimization, 10-stock covariance matrix modeling under both constrained (long-only) and unconstrained (short-selling allowed) regimes, CAPM linear regression to estimate Alpha and Beta relative to `DJI`, and an out-of-sample performance comparison of an optimized **$5 million mixed-asset portfolio** against standalone **Apple (`AAPL`)** stock.

**The objective is not simply to compute financial formulas, but to convert historical market data into clear, decision-ready asset allocation and risk management insights.**

---

<a name="problem-statement"></a>
## 🎯 Problem Statement

### Financial Modeling Task

**How can Markowitz portfolio optimization, CAPM risk modeling, and multi-asset diversification reduce portfolio volatility and maximize risk-adjusted returns compared to concentrated single-stock investing?**

This project addressed five core portfolio management challenges:

1. **Evaluating Historical Stock Performance:** Measuring daily return consistency, volatility, and Sharpe Ratios across 10 companies relative to the `DJI` benchmark.
2. **Identifying Efficient Portfolio Allocations:** Constructing the Efficient Frontier (`MSFT` & `WFC`) to locate the Minimum Variance and Optimal Risky (Tangency) portfolios.
3. **Optimizing Multi-Security Asset Allocation:** Applying 10×10 covariance matrix modeling and Excel Solver to compare long-only vs. unconstrained portfolio weights.
4. **Assessing Systematic Market Risk:** Running CAPM regressions against `DJI` to quantify Alpha (excess return), Beta (market sensitivity), and $R^2$ (explanatory power).
5. **Testing Practical Diversification Benefits:** Optimizing a **$5 million** bond-equity portfolio (`VBTLX` & `VFIAX`) and comparing its 2016 monthly stability directly against single-stock `AAPL`.

### Key Stakeholders

- **Portfolio & Asset Allocation Managers** — determining optimal security weights under risk and short-selling constraints.
- **Risk & Quantitative Analysts** — monitoring systematic risk (Beta), stock-specific excess returns (Alpha), and covariance structures.
- **Investment Committees & Individual Investors** — evaluating empirical evidence on diversified multi-asset stability versus single-stock concentration.

### Expected Deliverables

1. Daily Close and Adjusted Close return series and summary statistics across 10 equities and `DJI`.
2. `MSFT–WFC` Efficient Frontier chart, Minimum Variance Portfolio, and Optimal Risky (Tangency) Portfolio.
3. 10-stock Covariance Matrix and Solver-optimized Constrained vs. Unconstrained portfolios.
4. CAPM regression output table (`Alpha`, `Beta`, `R Square`) for all 10 securities benchmarked against `DJI`.
5. Optimized `$5M` `VBTLX–VFIAX` portfolio model, Jan–Jul 2016 monthly growth tracker, and `Portfolio vs. AAPL` executive deck.
6. Complete 31-page project documentation report (PDF).

---

<a name="core-financial-questions"></a>
## ❓ Core Financial Questions

The financial modeling workflow was designed to answer the following questions:

1. Which of the 10 analyzed stocks delivered the highest raw daily return, lowest volatility, and strongest risk-adjusted performance (Sharpe Ratio) during 2010–2016?
2. What exact `MSFT` and `WFC` allocation minimizes portfolio variance, and what allocation maximizes the Sharpe Ratio along the Efficient Frontier?
3. How much does expanding from a 2-stock portfolio to a 10-stock portfolio improve the Sharpe Ratio, and what is the practical trade-off between allowing short-selling (unconstrained) vs. long-only constraints?
4. Based on CAPM regression against `DJI`, which stocks are most aggressive (highest Beta), most defensive (Beta < 1), and strongest generators of excess return (Alpha)?
5. How should a **$5 million** portfolio be split between fixed income (`VBTLX`) and broad equities (`VFIAX`) to maximize risk-adjusted return?
6. Over January–July 2016, how did the optimized `$5M` mixed-asset portfolio perform in monthly return stability and capital growth compared to holding `AAPL` alone?

---

<a name="datasets"></a>
## 📂 Datasets

### Data Sources

- **Coursera / Wharton Historical Stock Data Repository:** Daily historical price datasets (2010–2016) for 10 publicly traded companies, the Dow Jones Industrial Average (`DJI`), and monthly `AAPL` stock prices (2015–2016).
- **Morningstar:** Historical monthly return data (**January 2012 – July 2016**) for Vanguard Total Bond Market Index Fund (`VBTLX`) and Vanguard 500 Index Fund (`VFIAX`).

### Included Market Data Workbooks

| Dataset File | Ticker / Index | Asset Class / Role | Coverage & Usage |
|---|---|---|---|
| `Apple (AAPL).xlsx` | `AAPL` | Technology Equity | Daily prices (2010–2016); return stats, 10-stock optimization, CAPM |
| `Apple (AAPL)_MONTHLY.xlsx` | `AAPL` (Monthly) | Technology Equity | Monthly prices (2015–2016); benchmark vs. `$5M` mixed-asset portfolio |
| `Microsoft (MSFT).xlsx` | `MSFT` | Technology Equity | Daily prices; 2-stock Efficient Frontier, 10-stock model, CAPM |
| `Wells Fargo (WFC).xlsx` | `WFC` | Financial Services | Daily prices; 2-stock Efficient Frontier, 10-stock model, CAPM |
| `Disney (DIS).xlsx` | `DIS` | Media & Entertainment | Daily prices; summary stats, 10-stock model, CAPM |
| `ConocoPhillips (COP).xlsx` | `COP` | Energy | Daily prices; summary stats, 10-stock model, CAPM |
| `Exxon Mobil (XOM).xlsx` | `XOM` | Energy | Daily prices; summary stats, 10-stock model, CAPM |
| `Google (GOOG).xlsx` | `GOOG` | Technology Equity | Daily prices; summary stats, 10-stock model, CAPM |
| `Baidu (BIDU).xlsx` | `BIDU` | International Tech | Daily prices; summary stats, 10-stock model, CAPM |
| `Tesla (TSLA).xlsx` | `TSLA` | Automotive / Clean Tech | Daily prices; summary stats, 10-stock model, CAPM |
| `Tata Motors (TTM).xlsx` | `TTM` | Global Automotive | Daily prices; summary stats, 10-stock model, CAPM |
| `Dow Jones Index (DJI).xlsx` | `DJI` | Equity Market Index | Daily prices; market benchmark for summary stats & CAPM regression |

**Access the Historical Market Data Workbooks:**

[Open Historical Market Data on GitHub](https://github.com/abhijit-singh-95628/wharton-financial-modeling-portfolio-optimization-capstone-project/tree/main/Historical%20Market%20Data)

---

<a name="tools-and-excel-techniques"></a>
## 🛠️ Tools & Excel Techniques

| Tool / Excel Feature | Purpose in Financial Modeling |
|---|---|
| **Microsoft Excel** | Daily & monthly return series, portfolio variance/SD modeling, compounding schedules, and financial charts |
| **Excel Solver (GRG Nonlinear)** | Constrained & unconstrained weight optimization for Minimum Variance, Tangency, 10-stock, and `$5M` mixed-asset portfolios |
| **Data Analysis ToolPak (Regression)** | OLS linear regression for CAPM modeling (`Alpha`, `Beta`, `R Square`, `Multiple R`) against `DJI` |
| **Matrix Algebra (`MMULT`, `TRANSPOSE`)** | Computing 10-stock portfolio variance via `=MMULT(Weights, MMULT(CovMatrix, TRANSPOSE(Weights)))` |
| **Statistical & Lookup Functions** | `AVERAGE`, `STDEV.P` / `STDEV.S`, `COVARIANCE.P` / `COVARIANCE.S`, `SUMPRODUCT`, `MIN`, `MAX`, `SQRT` |
| **Microsoft PowerPoint** | Executive presentation deck (*Mixed Asset Portfolio vs AAPL Stock Analysis*) |
| **GitHub** | Structured repository for financial models, historical datasets, presentation deck, and PDF documentation |

---

<a name="methodology"></a>
## 🔄 Methodology

The project executes a five-stage quantitative financial modeling workflow:

```text
STEP 1: HISTORICAL DATA COLLECTION & RETURN ANALYSIS (10 STOCKS + DJI)
                                ↓
STEP 2: TWO-STOCK EFFICIENT FRONTIER & SOLVER OPTIMIZATION (MSFT & WFC)
                                ↓
STEP 3: 10-SECURITY COVARIANCE MATRIX & SOLVER OPTIMIZATION (UNCONSTRAINED VS. LONG-ONLY)
                                ↓
STEP 4: CAPM REGRESSION ANALYSIS RELATIVE TO DJI (ALPHA, BETA, R²)
                                ↓
STEP 5: $5M MIXED-ASSET PORTFOLIO (VBTLX & VFIAX) VS. SINGLE-STOCK AAPL
