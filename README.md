# TestBench: Control Testing Workbench (synthetic data)

An Excel workbook that tests whether bank controls work, the way a control tester would: judge the design, draw a random sample, test each item with a formula, log the exceptions, and write a conclusion.

## Problem
A control that looks good on paper can still fail in practice. A tester cannot check every record, so the quality of the sample, the evidence and the conclusion all matter.

## What it does
For 5 synthetic bank controls, TestBench:
1. **Test of design:** assesses whether each control would work if followed (Control_Register)
2. **Test of operating effectiveness:** tests a random sample of 25 records per control with Excel formulas (Pass/Fail, plus a written evidence note for each Fail)
3. **Summary:** counts exceptions, calculates the exception rate and gives a conclusion per control
4. **Sample vs population:** applies the same test to all 500 records per control to check how well the sample reflected reality
5. **Memos:** one short testing memo per control (objective, procedure, results, conclusion, recommendation, whether to raise an issue)

## Controls tested
| Control | What is tested |
|---|---|
| C1 Payment approval | Payments above 50,000 need a different second approver, approved before payment date |
| C2 Access review | Quarterly reviewer sign-off exists, and leavers lose access within 2 days |
| C3 KYC completeness | ID proof, address proof and risk rating are all present |
| C4 Loan boarding | Loan amount and maturity date match the signed agreement |
| C5 Dispute deadline | Disputes are resolved within 10 business days (simplified rule) |

## Results
| Control | Sample exceptions | Conclusion | Population failures |
|---|---|---|---|
| C1 | 1 of 25 | Partially effective | 45 of 500 (9.0%) |
| C2 | 2 of 25 | Ineffective | 45 of 500 (9.0%) |
| C3 | 3 of 25 | Ineffective | 71 of 500 (14.2%) |
| C4 | 2 of 25 | Ineffective | 46 of 500 (9.2%) |
| C5 | 0 of 25 | Effective | 44 of 500 (8.8%) |

**Key finding: sampling risk (C5).** The sample of 25 found no late disputes, so the control looked effective. Testing all 500 records found 44 late ones (8.8%). A clean sample does not prove a clean population. For C5 the memo recommends testing the full population or a much larger sample.

## Excel skills used
`IF`, `AND`, `OR`, `COUNTIF`, `COUNTA`, `NETWORKDAYS`, `TEXT`, `TRIM`, cross-sheet references, percentage formatting.

## How I checked my work
I re-calculated every Pass/Fail count independently in Python and the results matched the Excel formulas.

## Assumptions and limitations
- **Synthetic data.** Samples and failures are generated; no real bank or customer data is used
- **Conclusion rule is my own teaching rule:** 0 exceptions = Effective, 1 = Partially effective, 2 or more = Ineffective. Real firms set their own tolerance
- **Severity rule is also a teaching rule:** population failure rate of 10% or more = High, 5-10% = Medium, under 5% = Low
- C5 uses a simplified 10-business-day rule; real Regulation E requirements have more detail
- Design assessments are my own judgement from a short control description, not from process walkthroughs
- One random sample of 25 per control (fixed seed); a different sample could give different results

## How to use
1. Open `TestBench_Completed.xlsx`
2. Start at **Summary**, then read **Memos**
3. Click any Pass/Fail cell in a `Sample_C#` sheet to see the formula
4. To regenerate the data, upload `TestBench.ipynb` to Google Colab and run the cells

## Files
- `TestBench_Completed.xlsx`: the finished workbook
- `TestBench.ipynb`: notebook that generates the synthetic populations and samples
- `summary.png`: screenshot of the Summary sheet
