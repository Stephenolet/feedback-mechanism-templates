# Feedback and Complaints Mechanism Templates

Templates for running a feedback and complaints mechanism in a humanitarian project: a form for recording feedback, a log that tracks deadlines, a handling procedure that keeps sensitive matters on a confidential route, and key messages on receiving cash safely. They are generic; replace the roles, timelines and channels with your own.

## Contents

| File | What it is |
| --- | --- |
| `feedback-form.md` | Printable form with a consent statement, an anonymous option, categories, priorities with response deadlines, and referral and follow-up fields. Sensitive matters are recorded by reference only |
| `templates/feedback-log.xlsx` | Excel log. The response due date is calculated from the priority. Days open are counted. Cases past the deadline turn red and sensitive categories turn amber. A summary sheet counts cases by category, channel, status and group, and gives the share closed within the deadline |
| `handling-procedure.md` | Steps from receiving feedback to closing the loop, with roles and deadlines; the confidential route for sexual exploitation and abuse, safeguarding, code of conduct and fraud; record keeping; and monthly reporting |
| `key-messages-safe-cash.md` | Short messages for people receiving cash or mobile money: assistance is free, keeping a PIN private, collecting money safely, spotting false messages, and the right to give feedback |
| `build-log.py` | Rebuilds the Excel log, so lists, deadlines or columns can be changed in one place |

## Response deadlines

| Priority | Use when | Respond within |
| --- | --- | --- |
| Critical | Risk to someone's safety, or any sensitive matter | 1 day |
| High | Someone is missing assistance they are entitled to | 3 days |
| Medium | Dissatisfaction with how assistance was delivered | 7 days |
| Low | Information requests, suggestions, positive feedback | 14 days |

To change them, edit `DAYS` in `build-log.py` and run `python build-log.py` (needs openpyxl). The log formulas were checked by recalculating them in LibreOffice with test cases.

## Using the form on phones

The form's fields map directly onto a mobile data collection form. If you collect feedback on phones, keep the same categories and priorities so the log and the reports stay comparable.

## Licence and citation

Released under the MIT License. Citation details are in `CITATION.cff`.
