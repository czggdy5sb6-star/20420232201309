"""Summarize and verify the measured values cited in the H1 worksheet."""

from __future__ import annotations

import argparse
import csv
import math
import statistics
from pathlib import Path


BASE = Path(__file__).resolve().parents[1]


def read_csv(path: Path) -> list[dict[str, str]]:
    if not path.is_file():
        raise FileNotFoundError(f"Missing result file: {path}")
    with path.open(encoding="utf-8-sig", newline="") as file:
        return list(csv.DictReader(file))


def find_one(rows: list[dict[str, str]], **criteria: str) -> dict[str, str]:
    matches = [
        row for row in rows
        if all(row.get(column) == value for column, value in criteria.items())
    ]
    if len(matches) != 1:
        raise ValueError(f"Expected one row matching {criteria}, found {len(matches)}")
    return matches[0]


def number(row: dict[str, str], column: str) -> float:
    try:
        value = float(row[column])
    except (KeyError, ValueError) as error:
        raise ValueError(f"Invalid numeric value for {column}: {row.get(column)!r}") from error
    if not math.isfinite(value):
        raise ValueError(f"Non-finite value for {column}: {value}")
    return value


def close(actual: float, expected: float, label: str) -> None:
    if not math.isclose(actual, expected, rel_tol=0, abs_tol=0.00005):
        raise ValueError(f"{label} mismatch: expected {expected:.4f}, got {actual:.6f}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--results",
        type=Path,
        default=BASE / "student-results",
        help="directory containing outputs from experiments.py (default: student-results)",
    )
    args = parser.parse_args()
    results = args.results if args.results.is_absolute() else BASE / args.results

    distances = read_csv(results / "A-real-distances.csv")
    neighbors = read_csv(results / "A-neighbors-seed42.csv")
    original = read_csv(results / "B-original-split.csv")
    cv_rows = read_csv(results / "B-training-only-cv.csv")
    stability = read_csv(results / "B-selection-stability.csv")
    selected_rows = read_csv(results / "B-selected-probes.csv")

    print("T2 distance evidence (seed=42):")
    distance_rows: dict[str, dict[str, str]] = {}
    for p in ("2", "7129"):
        row = find_one(distances, seed="42", p=p)
        distance_rows[p] = row
        print(
            f"  p={p}: mean={number(row, 'mean'):.4f}, "
            f"CV={number(row, 'cv'):.4f}, "
            f"median gap={number(row, 'gap_median'):.4f}"
        )
    close(number(distance_rows["2"], "mean"), 1.2688, "p=2 mean distance")
    close(number(distance_rows["7129"], "mean"), 118.1965, "p=7129 mean distance")
    close(number(distance_rows["2"], "cv"), 1.2328, "p=2 distance CV")
    close(number(distance_rows["7129"], "cv"), 0.1870, "p=7129 distance CV")

    print("T3 G001 nearest/farthest evidence:")
    neighbor_rows: dict[str, dict[str, str]] = {}
    for p in ("2", "7129"):
        row = find_one(neighbors, sample_id="G001", p=p)
        neighbor_rows[p] = row
        print(
            f"  p={p}: near={number(row, 'near'):.4f}, "
            f"far={number(row, 'far'):.4f}, R={number(row, 'R'):.4f}"
        )
    close(number(neighbor_rows["2"], "R"), 160.6959, "G001 p=2 R")
    close(number(neighbor_rows["7129"], "R"), 0.6665, "G001 p=7129 R")

    print("T4 original split balanced accuracy:")
    original_rows: dict[str, dict[str, str]] = {}
    for p in ("2", "7129"):
        row = find_one(original, p=p)
        original_rows[p] = row
        print(
            f"  p={p}: train={number(row, 'train_ba'):.4f}, "
            f"test={number(row, 'test_ba'):.4f}"
        )
    close(number(original_rows["2"], "test_ba"), 0.4964, "p=2 test BA")
    close(number(original_rows["7129"], "test_ba"), 0.7607, "p=7129 test BA")

    if len(cv_rows) != 18:
        raise ValueError(f"Expected 18 repeated-CV rows, found {len(cv_rows)}")
    print("Training-only repeated-CV validation BA:")
    method_values: dict[str, list[float]] = {}
    for method in ("all7129", "select20"):
        values = [
            number(row, "validation_ba")
            for row in cv_rows if row.get("method") == method
        ]
        if len(values) != 9:
            raise ValueError(f"Expected 9 folds for {method}, found {len(values)}")
        method_values[method] = values
        print(
            f"  {method}: mean={statistics.mean(values):.4f}, "
            f"min={min(values):.4f}, max={max(values):.4f}"
        )
    fold_scores = {
        (int(row["repeat"]), int(row["fold"]), row["method"]): number(row, "validation_ba")
        for row in cv_rows
    }
    select_wins = ties = 0
    for repeat in range(1, 4):
        for fold in range(1, 4):
            selected_score = fold_scores[(repeat, fold, "select20")]
            all_score = fold_scores[(repeat, fold, "all7129")]
            select_wins += selected_score > all_score
            ties += selected_score == all_score
    print(f"  select20 wins/ties/losses by matching fold: {select_wins}/{ties}/{9-select_wins-ties}")
    if (select_wins, ties, 9 - select_wins - ties) != (5, 2, 2):
        raise ValueError("Unexpected select20 win/tie/loss counts")

    if len(stability) != 36:
        raise ValueError(f"Expected 36 pairwise Jaccard values, found {len(stability)}")
    selected: dict[int, set[str]] = {}
    for row in selected_rows:
        split = int(row["split"])
        selected.setdefault(split, set()).add(row["probe"])
    if set(selected) != set(range(1, 10)) or any(len(probes) != 20 for probes in selected.values()):
        raise ValueError("Expected nine selected-probe sets, each containing 20 unique probes")
    jaccards = [number(row, "jaccard") for row in stability]
    observed_pairs: set[tuple[int, int]] = set()
    for row in stability:
        a, b = int(row["split_a"]), int(row["split_b"])
        pair = (a, b)
        if pair in observed_pairs or not 1 <= a < b <= 9:
            raise ValueError(f"Invalid or duplicate split pair: {pair}")
        observed_pairs.add(pair)
        intersection = len(selected[a] & selected[b])
        expected_jaccard = intersection / len(selected[a] | selected[b])
        if int(row["intersection"]) != intersection:
            raise ValueError(f"Intersection mismatch for split pair {a},{b}")
        close(number(row, "jaccard"), expected_jaccard, f"Jaccard for split pair {a},{b}")
    expected_pairs = {(a, b) for a in range(1, 10) for b in range(a + 1, 10)}
    if observed_pairs != expected_pairs:
        raise ValueError("Jaccard table does not contain every split pair exactly once")
    print(
        "Selection stability: "
        f"median Jaccard={statistics.median(jaccards):.4f}, "
        f"range={min(jaccards):.4f}-{max(jaccards):.4f}"
    )

    close(statistics.mean(method_values["all7129"]), 0.8441, "all7129 mean BA")
    close(min(method_values["all7129"]), 0.6944, "all7129 minimum BA")
    close(max(method_values["all7129"]), 1.0000, "all7129 maximum BA")
    close(statistics.mean(method_values["select20"]), 0.8858, "select20 mean BA")
    close(min(method_values["select20"]), 0.7500, "select20 minimum BA")
    close(max(method_values["select20"]), 1.0000, "select20 maximum BA")
    close(statistics.median(jaccards), 0.2702, "median Jaccard")
    close(min(jaccards), 0.1429, "minimum Jaccard")
    close(max(jaccards), 0.4286, "maximum Jaccard")
    print("H1 cited validation summaries match the recorded results.")


if __name__ == "__main__":
    main()
