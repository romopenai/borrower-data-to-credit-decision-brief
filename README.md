# From Borrower Data To Credit Decision Brief

This repository contains a financial-services demo workbook for **ChatGPT for Excel** titled **From Borrower Data To Credit Decision Brief**. The demo is built around a synthetic credit-underwriting use case in which an analyst starts with borrower and peer data in Excel, uses ChatGPT to reason across the data, and populates a polished **Credit Decision Brief** directly inside the workbook.

## Files

- `chatgpt_for_excel_credit_risk_demo.xlsx`: the demo workbook used in Excel
- `generate_excel_demo.py`: the generator script that rebuilds the workbook
- `requirements.txt`: Python dependency list for regenerating the workbook
- `steps.MD`: the live demo runbook and presenter flow
- `synopsis.md`: short synopsis copy for the demo

## Demo Concept

The workflow is designed to show that ChatGPT for Excel can do more than formulas or cleanup. Instead of manually sifting through borrower metrics, leverage and liquidity data, peer comparisons, and qualitative underwriting notes to draft a decision document, the user can have ChatGPT help generate a committee-ready brief directly where the data already lives.

## Regenerating the Workbook

Run:

```bash
python3 -m pip install -r requirements.txt
python3 generate_excel_demo.py
```

This rewrites `chatgpt_for_excel_credit_risk_demo.xlsx` from the current generator logic.

## Demo Flow

1. Review the featured borrower on `Borrower_Data`
2. Use ChatGPT for a quick underwriting-oriented reasoning pass
3. Use `Peer_Comparison` for context
4. Have ChatGPT populate the `Credit_Decision_Brief` sheet
5. Walk the audience through the recommendation, risks, mitigants, and decision summary

The detailed presenter script lives in `steps.MD`.
