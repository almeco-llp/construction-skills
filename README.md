# Construction skills for AI agents

Two free skills for contractors, estimators and project managers. They work in Claude, Claude Code, Codex, ChatGPT and other assistants that read the open Agent Skills format.

| Skill | Question it answers |
| --- | --- |
| [boq-revision-checker](skills/boq-revision-checker) | What changed between two revisions of a bill of quantities, and what does it cost? |
| [cash-gap](skills/cash-gap) | How much of our own money will this contract need, and on which day? |

## Install

```
npx skills add almeco-llp/construction-skills
```

In Claude Code:

```
/plugin marketplace add almeco-llp/construction-skills
/plugin install construction-skills@almeco-construction-skills
```

In the Claude app, download the folder of one skill as a ZIP file and upload it in the settings for skills.

## Example: cash gap

A six-month job for 880,000 with a cost of 740,000. The client pays 10% in advance, keeps 5% and pays 59 days after the invoice.

| Case | Own money needed |
| --- | --- |
| As in the contract | 278,000 |
| Every payment 30 days late | 414,000 |
| Every payment 60 days late | 524,000 |
| Without the advance | 342,000 |

The margin is 140,000, and the job still needs almost a third of its price in cash.

```
cd skills/cash-gap
python scripts/cash_gap.py examples/case.json report.xlsx
```

## How they work

The programs follow fixed rules and make no network calls. The assistant explains the result and prepares the next question or letter. Python 3.10 or newer and `openpyxl` are needed.

## Limits

The skills support a review. They do not replace an engineer, an accountant or a lawyer. Check the important points in the source document.

## More

Free, without a sign-up:

- [Six construction calculators in the browser](https://almeco-llp.github.io/construction-calculators/): truck trips, rebar weight, concrete order, dew point, contractor discount, asphalt tonnage.

Free files in our shop:

- [Construction estimate in Excel](https://almeco.gumroad.com/l/free-construction-estimate-template-excel): from quantities to a bid price.
- [Concrete, rebar and excavation calculator in Excel](https://almeco.gumroad.com/l/free-concrete-rebar-calculator-excel)
- [Building inspection checklist, 119 checks](https://almeco.gumroad.com/l/free-building-inspection-checklist)
- [Inspection and test plan with a filled example](https://almeco.gumroad.com/l/free-inspection-test-plan-itp-template-excel)

ALMECO LLP is an engineering and construction company in Almaty, Kazakhstan. More agents and templates for contractors are in [our shop](https://almeco.gumroad.com). Found a wrong result? Open an issue and describe the file layout.

Licence: MIT. Prepared with the help of AI.
