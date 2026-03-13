# ChatGPT for Excel Demo Steps

## Goal
Show a financial-services audience that ChatGPT for Excel can do more than formulas or memo cleanup. In this demo, ChatGPT reasons across borrower and peer data, then populates a polished `Credit_Decision_Brief` sheet directly in the workbook.

## Demo Setup
- Open `chatgpt_for_excel_credit_risk_demo.xlsx`
- Keep the ChatGPT for Excel pane visible
- Start on `Borrower_Data`
- Start with the `Credit_Decision_Brief` sheet still showing its placeholders

## Core Story
`I have borrower and peer data in Excel. Instead of just calculating ratios, ChatGPT can reason across the underwriting context and populate a committee-ready credit brief directly in the workbook.`

## Step-by-Step Walkthrough
### 1. Set up the borrower
- Open `Borrower_Data`
- Point to the highlighted borrower row: `Northstar Care Management`
- Briefly orient the audience to what is in the row: business description, growth, EBITDA trend, leverage, liquidity, and underwriting notes

Say:

`This is the kind of structured borrower snapshot an analyst might keep in Excel before taking a deal to committee.`

### 2. Show one reasoning moment in the pane
- Stay on `Borrower_Data`
- Ask ChatGPT:

```text
What are the 2-3 most important underwriting issues for Northstar, and why do they matter?
```

- Do not paste anything
- Use this moment to show that ChatGPT is identifying what matters, not merely restating cells

What to emphasize:
- It should highlight integration risk after the acquisition
- It should call out earnings pressure despite revenue growth
- It should note tighter covenant / coverage / liquidity cushion

Say:

`This is already beyond a formula. It is prioritizing the underwriting story, not just calculating a metric.`

### 3. Add peer context
- Move to `Peer_Comparison`
- Point to Harbor Point as the stronger peer and Evergreen as the weaker peer
- Either narrate the comparison yourself or ask:

```text
How does Northstar compare with the strongest and weakest peers here from a credit perspective?
```

- Keep this answer in the pane only

Say:

`Now we’ve added context. The question is not just whether Northstar has leverage, but how that risk looks relative to the rest of the sector set.`

### 4. Create the wow moment
- Go to `Prompt_Examples`
- Run the main prompt:

```text
Using the borrower and peer data in this workbook, populate the existing Credit_Decision_Brief sheet for Northstar Care Management. Keep the current layout and headings. Fill the recommendation, underwriting thesis, top risks, mitigants, diligence questions, peer context, and decision summary sections in concise committee-ready language. Do not add citations, worksheet names, cell references, or hyperlinks.
```

- Let ChatGPT write directly into the existing brief sheet

What to emphasize:
- This is the main proof point
- ChatGPT is filling a polished analyst artifact, not just answering a question
- The artifact is the type of executive-ready brief an analyst would normally have to draft by hand

Say:

`This is the jump from analysis support to workflow acceleration. It’s not just telling me something about the sheet. It’s filling the next deliverable in the process.`

### 5. Open the populated brief
- Move to `Credit_Decision_Brief`
- Walk through the sections in order:
  - preliminary recommendation
  - underwriting thesis
  - top risks
  - mitigants
  - diligence questions
  - peer context
  - decision summary

What to emphasize:
- The structure itself is valuable
- The content is more than a summary; it is organized for a committee audience
- This is not something Excel formulas would generate, and it looks presentation-ready because the layout was designed for the meeting

Say:

`What matters here is not only the language. The layout is already presentation-ready, and ChatGPT is filling it with actual underwriting judgment.`

### 6. Land the conclusion
- Read the recommendation and one or two risk points
- Close on the value proposition

Say:

`The analyst still owns the judgment. But instead of moving from spreadsheet to Word or PowerPoint and building a first draft manually, ChatGPT can populate a decision-ready brief directly where the data already lives.`

## Short Version
If you need to compress this:

1. Open `Borrower_Data`
2. Ask the quick underwriting-issues prompt
3. Open `Prompt_Examples`
4. Run the `Credit_Decision_Brief` population prompt
5. Open the brief and walk the audience through the recommendation and top risks

## Fallback Prompt
Use this if the full committee pack is too long or inconsistent in rehearsal:

```text
Populate the existing Credit_Decision_Brief sheet with a shorter version for Northstar. Fill only recommendation, top risks, mitigants, and decision summary. Keep the current layout and headings. Do not include worksheet references, cell references, or hyperlinks.
```

## Watchouts
- Rehearse once to confirm ChatGPT for Excel can write into the intended sections of `Credit_Decision_Brief`
- Keep the quick analysis answer in the pane; the populated brief is the real end state
- If the main prompt becomes too verbose, use the fallback lighter version
- If ChatGPT inserts worksheet references or links, ask it to rewrite the brief without citations or visible references

## Success Criteria
- One visible reasoning moment in the ChatGPT pane
- One visible “action” moment where ChatGPT fills the executive brief directly in Excel
- The populated brief looks like a real committee artifact, not a generic summary
- The full flow fits in 5-6 minutes
