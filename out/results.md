# Shape Journal simulation results

engine: `C:\Users\zhang\Doubao\chats\2026-11-30\new-chat\shape-journal`

## E1 — tape-level sensitivity

| site | C (mm) | truth (mm) | engine−truth (mm) | hull−surface (mm) | ±2 cm (mm/cm) | ±5 cm (mm/cm) | mean slope ±5 cm (mm/cm) |
|---|---|---|---|---|---|---|---|
| hip | 901.49 | 901.645 | -0.1554 | -0.0 | 14.533 | 16.468 | 13.134 |
| waist | 777.3 | 777.434 | -0.1342 | -0.0 | 1.363 | 3.252 | 0.223 |
| chest | 910.307 | 910.465 | -0.1575 | -0.0 | 12.587 | 12.967 | 11.071 |

## E2 — tape-level migration under simulated waist reduction

anchored plane locked at the first-visit coarse level: 260.0 mm

| Δ (cm) | truth (mm) | adaptive fine (mm) | adaptive 16-step (mm) | anchored (mm) | true Δ (mm) | bias fine (mm) | bias 16-step (mm) | bias anchored (mm) | anchored abs err (mm) | level fine (mm) | level 16-step (mm) |
|---|---|---|---|---|---|---|---|---|---|---|---|
| 0 | 777.434 | 777.3 | 777.557 | 777.557 | 0.0 | 0.0 | 0.0 | 0.0 | 0.123 | 250.0 | 260.0 |
| 1 | 767.432 | 767.289 | 767.78 | 767.78 | -10.002 | -0.009 | 0.225 | 0.225 | 0.348 | 245.0 | 260.0 |
| 2 | 757.431 | 757.196 | 757.549 | 758.002 | -20.003 | -0.101 | -0.005 | 0.448 | 0.571 | 245.0 | 235.0 |
| 3 | 747.429 | 747.098 | 747.294 | 748.225 | -30.005 | -0.197 | -0.258 | 0.673 | 0.796 | 240.0 | 235.0 |
| 4 | 737.427 | 736.919 | 737.039 | 738.447 | -40.007 | -0.374 | -0.511 | 0.897 | 1.02 | 240.0 | 235.0 |
| 5 | 727.425 | 726.741 | 726.784 | 728.67 | -50.009 | -0.55 | -0.764 | 1.122 | 1.245 | 240.0 | 235.0 |
| 6 | 717.424 | 716.529 | 716.529 | 718.893 | -60.01 | -0.761 | -1.018 | 1.346 | 1.469 | 235.0 | 235.0 |
| 7 | 707.422 | 706.274 | 706.274 | 709.115 | -70.012 | -1.014 | -1.271 | 1.57 | 1.693 | 235.0 | 235.0 |
| 8 | 697.42 | 696.019 | 696.019 | 699.338 | -80.014 | -1.267 | -1.524 | 1.795 | 1.918 | 235.0 | 235.0 |

## E3 — minimum detectable change (95%, placement SD 5 mm)

| case | sensitivity (mm/cm) | σ_C (mm) | MDC95 (mm) | MDC95 (cm) | weekly 5 mm | monthly 20 mm |
|---|---|---|---|---|---|---|
| waist, tape level within ±2 cm | 1.363 | 0.681 | 1.889 | 0.189 | yes | yes |
| waist, tape level within ±5 cm | 3.252 | 1.626 | 4.507 | 0.451 | yes | yes |
| chest, tape level within ±2 cm | 12.587 | 6.293 | 17.445 | 1.744 | no | yes |
| chest, tape level within ±5 cm | 12.967 | 6.483 | 17.971 | 1.797 | no | yes |
| hip, tape level within ±2 cm | 14.533 | 7.267 | 20.142 | 2.014 | no | no |
| hip, tape level within ±5 cm | 16.468 | 8.234 | 22.823 | 2.282 | no | no |
| adaptive rule, 5 mm scan grid | 1.363 | 0.197 | 0.545 | 0.055 | yes | yes |

meta: worst_adaptive_bias_fine_mm = 1.267, worst_adaptive_bias_coarse_mm = 1.524, max_level_shift_fine_mm = 15.0, max_level_shift_coarse_mm = 25.0

Figures: `fig1_waist_profile.svg`, `fig2_bias.svg`, `fig3_height_shift.svg`, `fig4_accuracy.svg`
