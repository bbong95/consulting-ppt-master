# Studio chart craft
Chart first asks “what comparison supports the governing message?” not “which chart looks fancy?”. Use underlying values, not approximate transcriptions; record unit, period, population, denominator and source. Keep exact numbers in data and explicit labels or source table. Where display rounding is authorized, state it. Never treat invented samples as facts. No chart without comparable data.

| Analytical intent | Studio component | Native edit contract | Design emphasis |
|---|---|---|---|
| Ranking or comparison | rank | editable shape bars and dots, JSON | sort only if order not meaningful, zero baseline, highlight focal item |
| Time trend | line | Office line + workbook | chronological labels, direct observations, no invented interpolation |
| Incremental bridge | waterfall | editable vector + JSON | initial/steps/total check, direction and exact deltas |
| Before/after difference | dumbbell | editable vector + JSON | shared scale, two direct value labels |
| Part-to-whole | share | editable vector + JSON | proportional area, verify positive denominator and total |
| Dominant share | donut | Office doughnut + workbook | 2–4 categories, direct external legend and hero value |
| Positive/negative change | diverging | editable vector + JSON | center zero, common absolute scale, sign labels |
| Matrix patterns | heatmap | editable cells/shapes + JSON | common domain (demo 0–100), labels and legend |
| Discrete categories | column | Office column + workbook | zero baseline, endpoint emphasis only if justified |
| Relationship | scatter | editable vector + JSON | common scales (demo 0–100), no causality claim |
| Two time points | slope | editable vector + JSON | true shared scale, check labels don't collide |
| Target vs result | bullet | editable vector + JSON | target mark, common scale, label both numbers |
| Percent composition | waffle | 100 independent native shapes + JSON | only whole-number shares summing to 100, no invented rounding |
| Group trends | small_multiples | editable vector + JSON | identical axes and time labels, same range |

Special forms not supported by this renderer use other tested native tools or custom components. Separate chart data fidelity from chart appearance. For standard Office charts, prefer embedded editable data; custom vector forms remain edit-point/shape editable but regeneration is required when changing data. If chart callout or legend is detached, update both upon workbook edits. Verify cache and workbook cells, category order, sign, units, scale and visual label positions. Never use aesthetic effects (perspective distortion, fake volumetric bars, gradients across value lengths) that alter comparisons. Quantitative chart 3D is normally prohibited, spatial technical architecture can use isometric depth if not implying quantitative area.

Review checklist: (1) claim verified (2) right analytical encoding (3) scale/denominator correct (4) actual numeric data match (5) highlight meaningful (6) direct label readable (7) enough whitespace (8) source visible (9) editable appropriate object type (10) final frame equivalent to motion state. Record actual render paths and issues; repeat after changes. Color contrast must be tested where practical; color must not be sole signal.
