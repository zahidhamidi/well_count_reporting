# InterACT Well Count Scripts

This folder now contains the manual and related scripts in one place.

## Files

- `well_count_manual_local.py`
  - User-facing runner.
  - Supports simple CLI usage:
    - `python well_count_manual_local.py <input path>`

- `well_count_optimized.py`
  - Main optimized processing engine.
  - This file is actively used by the manual script and app backend, so it is kept.

- `well_count_finalized_v2.py`
  - Legacy reference processor used by optimized flow for compatibility.

- `well_count_country_code_list.py`
  - Country dictionary dependency.

## Typical Run

```bash
python /Users/zahidhamidi96/Projects/well_count_tool/interact_well_count/well_count_manual_local.py /Users/zahidhamidi96/Downloads/Monthy Active Well Report 20260623.xlsx
```

## Outputs

- 5 basin files: EAF, MENA, ASIA, AMR, NAL
- 1 consolidated cost file: Well Count Cost Recharge Summary

## Notes

- `well_count_optimized.py` was not removed because it is required.
- Output defaults to the user Downloads folder unless overridden by env/config in the manual script.
