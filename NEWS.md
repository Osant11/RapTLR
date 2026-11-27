# Add news here

## RapTLR (development)

### New features

* `fct_mst_aes()`: `arg_trt_flt = NULL` (the default) now filters AEs where **any**
  treatment arm meets the frequency threshold (`arg_frq`), rather than erroring. The
  trailing sentence reads "in any treatment group" when no arm is specified. Existing
  calls that supply a specific arm are unaffected (backward compatible).
