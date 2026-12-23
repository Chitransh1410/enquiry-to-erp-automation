# Enquiry → ERP automation — salesmen's Excel enquiries into the master register, with rules

> A rules engine (and the matching Claude skill) that posts each salesman's daily enquiry workbook into the master inquiry register. It skips duplicates and sends problem rows to an Exceptions sheet with a reason.

![Preview, then commit: clean rows entered with live formulas, exceptions logged](docs/images/run.png)

## The business problem

Salesmen captured enquiries in their own Excel files, and someone retyped them into the ERP. That meant duplicates, missing customer codes, and quantities of zero getting through, plus hours of data entry every day.

## Who uses it

- **Salesmen**: keep using Excel, no new tool to learn
- **Sales coordinator / estimation**: reviews the preview and commits
- **ERP**: receives clean, coded rows

## Use case: how it works day to day

1. Salesmen save `Inquiry_<Name>.xlsx` to a shared *Estimation* folder.
2. Run the processor, or ask Claude using the skill. It prints a preview: rows to enter, rows going to Exceptions with reasons, and duplicates skipped.
3. After confirmation it writes the register. Entry numbers continue the sequence, Status is `Open`, and *Inquiry Value* is a live formula, never a typed number.
4. The cleaned register is keyed into the ERP by a recorded Claude skill.

## What I built

- `src/process_inquiries.py`: the rules engine (openpyxl, formulas preserved, dd-mmm-yyyy dates)
- `skill/SKILL.md`: the same rules written as a Claude skill, so a non-developer can run it in plain English
- `sample_data/`: synthetic workbooks, and `tests/`: rule tests including "preview never writes"

## Architecture

![Architecture](docs/images/architecture.png)

## How I delivered it (FDE approach)

- Wrote the rules down with the sales coordinator *before* automating, including which failure wins when a row fails more than one check
- Preview-then-commit by design, so the people accountable for the register stay in control
- Tested on my own PC with an Excel-only practice run first, then rolled out to the sales team

## Outcome

- Daily enquiry entry reduced to a review step; duplicates and uncoded customers stopped at the door with a clear reason

## Tech stack

Python · openpyxl · pytest · Claude skill

## Run it

```bash
pip install -r requirements.txt
python sample_data/make_samples.py
python src/process_inquiries.py --register sample_data/Master_Inquiry_Register.xlsx sample_data/Inquiry_*.xlsx
python src/process_inquiries.py --register sample_data/Master_Inquiry_Register.xlsx sample_data/Inquiry_*.xlsx --commit
pytest -q
```

## About the data

Built for a mid-size manufacturer in the GCC. The sample workbooks and demo database in this repo are synthetic. No company data is included.

## Author

**Chitransh Meena** — Data Analyst working as a forward-deployed builder inside a manufacturing business: sitting with the people who run sales, the plant, procurement and finance, then shipping the tool that fixes their problem.

[GitHub](https://github.com/Chitransh1410) · [LinkedIn](https://www.linkedin.com/in/chitransh141) · [Portfolio](https://chitransh1410.github.io)
