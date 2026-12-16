# Vitzrocell AI-Assisted Equity Research

A compact equity-research project using public filings, LLM-assisted document structuring, and reproducible Python analysis.

## Investment question

> Can Vitzrocell's Smart Meter, High-Temperature and Defense battery businesses justify its valuation without relying on AI data-center optionality?

Base-case design choice: AI data-center revenue is set to zero.

## Key output

| Metric | Dec 2026 (latest) | Jul 2026 |
|---|---|---|
| Reference price | KRW 25,050 | KRW 27,500 |
| Base-case value | KRW 23,000 | KRW 35,000 |
| Upside / downside | -8% | +27% |
| View | Neutral | Positive |
| 2027E revenue | KRW 325.8bn | KRW 358.7bn |
| 2027E operating margin | 27.5% | 29.0% |
| 2027E EPS | KRW 1,578 | KRW 1,910 |
| Valuation method | 5-year DCF | Target P/E |

The December update reflects 3Q26 results, the August warehouse fire, the Innova acquisition effect and the KRW 122bn capex plan. The notebooks, data files and AI data-center assumption in this repository relate to the July version.

## View the research

- [Korean company research report, Dec 2026 (latest)](investment_idea/Minha_Lim_Vitzrocell_Company_Research_Report_KR_202612.pdf)
- [Korean company research report, Jul 2026](investment_idea/Minha_Lim_Vitzrocell_Company_Research_Report_KR.pdf)
- [Four-page Korean company research report (PDF)](investment_idea/Minha_Lim_Vitzrocell_Company_Research_Report_KR.pdf)
- [One-page investment idea](investment_idea/Minha_Lim_Vitzrocell_Investment_Idea.pdf)
- [Historical analysis notebook](notebooks/01_historical_analysis.ipynb)
- [Forecast and valuation notebook](notebooks/02_forecast_valuation.ipynb)
- [Source-linked research dataset](data/vitzrocell_research_dataset.xlsx)
- [Forecast model](data/vitzrocell_forecast_model.xlsx)
- [Scenario valuation output](outputs/scenario_valuation.csv)
  
## Workflow

```text
Public filings and IR materials
        ↓
LLM-assisted extraction and classification
        ↓
Source-linked research dataset
        ↓
Python validation and financial analysis
        ↓
Forecast and scenario valuation
        ↓
Human review
        ↓
One-page investment idea
```

## Division of work

| LLM-assisted tasks | Python tasks |
|---|---|
| Identify candidate metrics and relevant passages | Load and reshape the structured dataset |
| Translate Korean disclosures into English research terminology | Validate record structure, source IDs, and classifications |
| Separate facts, management claims, assumptions, and gaps | Calculate growth, margins, FCF conversion, and EPS |
| Draft follow-up questions and invalidation conditions | Run Bear / Base / Bull valuation and sensitivity analysis |
| Compress verified findings into English research writing | Export reproducible tables and charts |

The LLM does **not** independently calculate the target price or overwrite source values. Numerical calculations are performed in Python or spreadsheet formulas.

## Validation controls

- Material inputs retain a source ID.
- Reported figures are separated from author estimates.
- Annual, quarterly, and preliminary periods are distinguished.
- Data gaps are retained instead of silently filled.
- Innova stand-alone performance is not presented as a verified fact where disclosure is insufficient.
- AI data-center revenue is zero in the Base case.
- Bear, Base, and Bull scenarios are shown instead of a single-point forecast.

## Repository structure

```text
vitzrocell-ai-equity-research/
├── README.md
├── requirements.txt
├── investment_idea/
├── notebooks/
│   ├── 01_historical_analysis.ipynb
│   └── 02_forecast_valuation.ipynb
├── data/
│   ├── vitzrocell_research_dataset.xlsx
│   └── vitzrocell_forecast_model.xlsx
├── outputs/
│   ├── historical_financial_metrics.csv
│   ├── product_forecast.csv
│   ├── scenario_valuation.csv
│   └── scenario_target_prices.png
└── methodology/
    ├── prompts.md
    ├── sources.md
    ├── research_record.schema.json
    └── llm_extraction_example.json
```

## Reproduce the analysis

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
jupyter notebook
```

Run the notebooks in this order:

1. `notebooks/01_historical_analysis.ipynb`
2. `notebooks/02_forecast_valuation.ipynb`

The notebooks locate the repository root automatically and write generated files to `outputs/`.

## Limitations

- Some 2025 product-group values are clearly labeled secondary-source estimates.
- Innova's stand-alone revenue, margin, and working-capital data are not fully disclosed.
- Forecasts and valuation multiples are author estimates.
- The net-cash value used for EV/EBIT is a rounded cross-check assumption, not the primary valuation method.
- This is a recruitment research sample, not investment advice.
