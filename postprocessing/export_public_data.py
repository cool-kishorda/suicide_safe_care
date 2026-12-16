"""Authors only: copy the public-safe analysis outputs into data/ for the repository.

The analysis scripts write to the authors' private working folder (see paths.py). This
copies the outputs a reader needs, and the expert-reviewed tool taxonomy that tool-name
resolution starts from, into the public data/ folder:
  data/inputs/Screening Tool Analysis.xlsx
  data/outputs/Supporting_Material/*.csv|json    (all analysis outputs)
  data/outputs/Additional_files_CSV/*.csv         (the Additional files, as CSV)
  data/outputs/Additional_file_*.xlsx             (the Additional files, as Excel)
  data/outputs/Figure1_pipeline_diagram.png
Nothing else from the private folder (manuscript, response letter, the expert's working
files, annotation packets, sign-off and adjudication workbooks) is copied.
"""
import glob
import os
import shutil

from paths import PRIVATE_REV, SCREENING_XLSX

PUBLIC = "data/outputs"


def copy(src, dst):
    if os.path.exists(dst) and os.path.samefile(src, dst):  # taxonomy already read from data/inputs
        return
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)


def main():
    assert os.path.isdir(PRIVATE_REV), "private working folder not found; nothing to export"
    n = 0
    copy(SCREENING_XLSX, "data/inputs/Screening Tool Analysis.xlsx")
    for pattern, sub in [("Supporting_Material/*.csv", "Supporting_Material"),
                         ("Supporting_Material/*.json", "Supporting_Material"),
                         ("Additional_files_CSV/*.csv", "Additional_files_CSV"),
                         ("Additional_file_[1-5]_*.xlsx", ""),
                         ("Figure1_pipeline_diagram.png", "")]:
        for src in glob.glob(f"{PRIVATE_REV}/{pattern}"):
            if "Tool_List" in src:  # superseded working file, not part of the submission
                continue
            copy(src, os.path.join(PUBLIC, sub, os.path.basename(src)))
            n += 1
    print(f"Exported {n} output files to {PUBLIC}/ and the taxonomy to data/inputs/")


if __name__ == "__main__":
    main()
