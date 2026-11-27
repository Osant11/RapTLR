# RapTLR 0.0.5

## New Features

- `fct_var_text_group()`: Added `arg_show_overall_pct` parameter (default `TRUE`) to
  optionally hide the overall percentage prefix from each category entry. When set to
  `FALSE`, the output reads `"WHITE (32.2% on Xanomeline High Dose, ...)"` instead of
  `"90.6% WHITE (32.2% on Xanomeline High Dose, ...)"`. Backward compatible. (#001)

- `fct_mst_aes()`: `arg_trt_flt = NULL` (the default) now filters AEs where **any**
  treatment arm meets the frequency threshold (`arg_frq`), rather than erroring. The
  trailing sentence reads "in any treatment group" when no arm is specified. Existing
  calls that supply a specific arm are unaffected (backward compatible). (#002)

---

# RapTLR 0.0.4

## Bug Fixes

- `addTLF2TLR()`: Fixed bold formatting on TOC output IDs. Used a hand-crafted 5-run
  OOXML paragraph with `\* MERGEFORMAT` so bold survives `Ctrl+A → F9` field updates.

- `addTLF2TLR()`: Fixed `def_expr` ordering bug where `idui` was referenced before
  assignment in the same loop iteration.

- `addTLF2TLR()`: Fixed landscape orientation detection for RTF-to-DOCX converted files
  that have landscape page dimensions but lack the `w:orient="landscape"` XML attribute.

- `addLink()`: Added fallback to `row_id == 1` lookup when `is_header` is `FALSE` for
  all rows, so manually-created TLF `.docx` files are bookmarked correctly.
