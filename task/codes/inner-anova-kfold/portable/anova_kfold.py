"""Create the 30 inner-fold ANOVA worksheets from Data.xlsx."""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font
from sklearn.feature_selection import f_regression
from sklearn.model_selection import KFold

FEATURE_COUNTS = (3, 5, 8)
SEED = 42


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Path to Data.xlsx")
    parser.add_argument("--output", type=Path, help="Path for the new workbook")
    args = parser.parse_args()
    output = args.output or args.source.with_name("ANOVA_KFold_Data.xlsx")
    if output.exists():
        parser.error(f"Output already exists. Choose a new --output path: {output}")

    data = pd.read_excel(args.source, sheet_name="Train_Data")
    columns = data.columns.tolist()
    if len(columns) != 9 or columns[-1] != "Power":
        raise ValueError("Train_Data must have eight predictors followed by Power.")

    values = data.to_numpy(dtype=float)
    if not np.isfinite(values).all():
        raise ValueError("Train_Data contains missing or non-finite values.")

    X = values[:, :-1]
    y = values[:, -1]
    folds = KFold(n_splits=5, shuffle=True, random_state=SEED)
    splits = []

    for number, (train_rows, test_rows) in enumerate(folds.split(X), start=1):
        # Rank features using this fold's training rows and targets only.
        f_scores, _ = f_regression(X[train_rows], y[train_rows])
        ranked = np.argsort(-f_scores, kind="stable")
        splits.append((number, train_rows, test_rows, ranked))

        print(f"Fold {number}: {len(train_rows)} train, {len(test_rows)} test")
        for k in (3, 5):
            names = [columns[index] for index in ranked[:k]]
            print(f"  k={k}: {', '.join(names)}")

    workbook = Workbook(write_only=True)
    bold = Font(bold=True)

    for k in FEATURE_COUNTS:
        for number, train_rows, test_rows, ranked in splits:
            # Keep the selected predictors in source column order and Power last.
            selected = sorted(ranked[:k].tolist()) + [len(columns) - 1]
            for partition, row_indices in (("Train", train_rows), ("Test", test_rows)):
                sheet = workbook.create_sheet(f"K{k}_Fold{number}_{partition}")
                header = [WriteOnlyCell(sheet, value=columns[i]) for i in selected]
                for cell in header:
                    cell.font = bold
                sheet.append(header)
                for row in values[np.ix_(row_indices, selected)].tolist():
                    sheet.append(row)

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as directory:
        temporary = Path(directory) / output.name
        workbook.save(temporary)
        temporary.replace(output)
    print(f"Saved {len(workbook.sheetnames)} sheets to {output}")


if __name__ == "__main__":
    main()
