"""Where the analysis scripts read inputs and write outputs.

The authors keep a private working folder (docs/BMC_Submission/Revision 1) that is never
published. When it is absent, as in a clone of the public repository, every script reads
from and writes to the public data/ folder instead, so the whole analysis can be rerun
from the repository alone (see README.md).
"""
import os

PRIVATE_REV = "docs/BMC_Submission/Revision 1"
PUBLIC_OUT = "data/outputs"

# Output root: the private working folder if present, otherwise data/outputs.
REV = PRIVATE_REV if os.path.isdir(PRIVATE_REV) else PUBLIC_OUT
SUPP = f"{REV}/Supporting_Material"

# The domain-expert-reviewed tool taxonomy that tool-name resolution is anchored to.
_SCREENING_CANDIDATES = [
    "data/inputs/Screening Tool Analysis.xlsx",
    "docs/BMC_Submission/Original Submission/Supporting_Material/Screening Tool Analysis.xlsx",
]
SCREENING_XLSX = next((p for p in _SCREENING_CANDIDATES if os.path.exists(p)), _SCREENING_CANDIDATES[0])

os.makedirs(SUPP, exist_ok=True)
