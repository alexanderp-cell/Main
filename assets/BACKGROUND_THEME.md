# MPT HTML background theme

Standing rule for every new weekly MPT HTML report:

1. **Pick a new aircraft photo** from a different **civil commercial airline**
   (Wikimedia Commons, free license). Rotate airlines — do not reuse the same
   carrier/photo as the previous week unless asked.
2. **Composition:** aircraft clearly visible (side / ¾ / taxi / airborne). Avoid
   ramp clutter — no trucks, loaders, or jet bridges covering most of the plane.
3. **Page overlay style (locked):** light translucent wash over a fixed
   `background-attachment: fixed` photo so the plane stays readable behind the
   whole page, not only in the hero. Cards stay semi-transparent with light blur.
4. Save as `assets/<airline-or-type>.jpg` + matching `*.ATTRIBUTION.txt`, embed via
   `data_uri(...)` in `generate_mpt_delay_report.py`, and ship a cache-busting
   copy like `output/mpt_delay_<date>_<tag>.html`.

Current example: KLM Boeing 777-200ER (PH-BQA, lkarasawa) — clear full side view.
Previous: Lufthansa Boeing 747-8 (D-ABYT, Masahiro TAKAGI).
