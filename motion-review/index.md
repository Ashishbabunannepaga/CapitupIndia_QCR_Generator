# CapitupIndia_QCR_Generator: motion review (branch feat/motion-patterns vs main)

All screens were captured with **synthetic data**: the harness seeds made-up motor QCR results (insured "Demo Industries Pvt Ltd", insurers "INSURER A/B/C", vehicle "DEMO MOTORS SAMPLE SEDAN", registration TS00XX0000) into session state, and the Gemini client is disabled, so no API call is made. 1440x900.

"Frames" strips are left to right, with the animation slowed 10x. A `-before` strip shows the same interaction on main.

| File | What it shows |
|---|---|
| 01-motor-module-before.png / -after.png | Motor QCR module with the comparison preview, at rest (resting frame identical) |
| 03-audit-expander-before.png / -after.png | Underwriter audit log with the first expander open |
| 04-domain-dropdown-before.png / -after.png | Sidebar "Select Insurance Domain" list open |
| 05-health-module-before.png / -after.png | Health (GMC) module after switching domain |
| 06-module-switch-frames.png | Switching Motor to Health: the new module fades in and rises 10 px in 220 ms (plays only on a domain change, not on reruns) |
| 06-module-switch-frames-before.png | Same switch on main (instant swap) |
| 07-dropdown-unroll-frames.png | Domain list unrolling from the edge that touches its field |
| 07-dropdown-unroll-frames-before.png | Same on main |
| 08-expander-unfold-frames.png | Audit-log expander: body settles in from its header |
| 08-expander-unfold-frames-before.png | Same on main |
| 09-page-entrance-frames.png | Page load: one 260 ms opacity fade |
| 09-page-entrance-frames-before.png | Same load on main |
