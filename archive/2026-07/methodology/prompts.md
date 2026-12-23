# LLM Prompts Used in the Research Workflow
These prompts document how the LLM was used for structured extraction, evidence checking, and final synthesis. Numerical calculations were performed in Python or spreadsheet formulas.

---

## Structured financial extraction

# Prompt 1 - Source-linked structured extraction

Use this prompt with one filing or IR excerpt at a time.

```text
You are assisting an equity-research analyst. Extract only information explicitly supported by the supplied source.

SOURCE METADATA
- source_id: {SOURCE_ID}
- document_title: {TITLE}
- reporting_period: {PERIOD}
- scope: {CONSOLIDATED_OR_SEPARATE}
- page_or_section: {PAGE_OR_SECTION}

TASK
Return a JSON array conforming to the supplied research-record schema.

Rules:
1. Do not infer a missing value.
2. Preserve the source unit and reporting period.
3. Label each item as one of: reported_fact, management_claim, external_signal, data_gap.
4. Include a short source excerpt and page/section reference.
5. When annual, quarterly, cumulative and preliminary figures could be confused, flag the ambiguity in follow_up.
6. Do not calculate margins, growth rates, EPS or target prices.

SOURCE TEXT
{SOURCE_TEXT}
```

---

## Claim validation

# Prompt 2 - Claim and contradiction validation

```text
Evaluate the investment claim only against the evidence records supplied below.

Return:
- status: supported | partially_supported | unsupported | contradicted
- supported_elements
- unsupported_elements
- contradictions
- safer_rewrite
- required_follow_up
- evidence_record_ids

Rules:
1. Do not use outside knowledge.
2. Distinguish reported facts from author assumptions.
3. A secondary-source estimate cannot be rewritten as a company-reported figure.
4. If acquisition contribution and organic growth cannot be separated, state that limitation explicitly.
5. Do not approve a numerical claim unless the period, scope and unit match.

CLAIM
{CLAIM}

EVIDENCE RECORDS
{EVIDENCE_RECORDS}
```

---

## One-page synthesis

# Prompt 3 - Evidence-constrained one-pager synthesis

```text
Draft an English equity-research one-pager using only the verified facts and clearly labeled author assumptions below.

Required sections:
- one-sentence investment thesis
- three reasons for selecting the company / variant view
- fundamental outlook table
- valuation and scenario range
- catalysts
- risks and explicit invalidation conditions

Rules:
1. Keep reported facts, secondary-source estimates and author forecasts visibly distinct.
2. Do not add AIDC revenue to the base case.
3. Use the rounded target price when stating headline upside.
4. Do not describe Innova stand-alone revenue or organic growth as verified unless directly disclosed.
5. Include source markers for material historical claims.
6. Use no more than one A4 page.

VERIFIED FACTS
{VERIFIED_FACTS}

AUTHOR ASSUMPTIONS
{AUTHOR_ASSUMPTIONS}

MODEL OUTPUTS
{MODEL_OUTPUTS}
```
