# WSTUCReports
## Ghost Risk Checkpoints

`pages/11_Ghost_Risk_Checkpoints.py` lists, at each checkpoint in a semester, the
students at risk of **ghosting** a block (F with a zero mark), with a risk tier
(High / Medium / Low), the reasons and a suggested action. The rules are the
simple indicators from *Ghost Students: Early Warning Indicators, Spring 2026*
(no model) and live in `student_tracker/ghost_risk.py`.

| Checkpoint | Indicator | Tier |
|---|---|---|
| Before Week 1 | Ghosted any block last semester; failed (U) last semester's prep | High |
| Week 2 of Block k | Failed Block k−1 **and** zero prep hits in weeks 1–2 of Block k | High |
| Week 2 of Block k | Failed Block k−1 only | Medium |
| Week 2 of Block k | Zero prep hits in weeks 1–2 of Block k only | Low |
| End of W4 / W8 | AS1 Unsatisfactory or no submission / AS2 no submission | High |
| After any ghost | Ghosted the block just finished | High |

Uploads: the re-reg workbook (required); the prep Class Reports from the
Engagement Report page (for the hit and AS indicators); last semester's
end-of-semester re-reg file (for Week 2 of Block 1); and a results extract with
marks - the only way to tell a ghost from an ordinary F, since the re-reg file
carries letter grades only. Without marks the page still runs, counting every
F / FNS as "failed (ghost or fail not distinguished)", and says so. At Week 2,
run once with the re-reg file (Medium flags) and again a week later with the
Week 2 Class Report added (High / Low).

Tests use synthetic students only:

```
pip install -r requirements-dev.txt
python -m pytest tests
```
