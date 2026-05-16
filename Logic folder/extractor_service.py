"""
extractor_service.py

API-adapted version of Pdf_to_excel_logic.py.
All extraction logic is identical — the only differences are:
  - No CONFIG block / hardcoded file paths
  - No CLI entry point (no main, no __main__)
  - Two unguarded debug prints made conditional on print_debug
  - New public function: extract_to_bytes(pdf_bytes, page_list) -> bytes

Import and call extract_to_bytes() from the web app. Do not edit logic here —
edit Pdf_to_excel_logic.py and mirror changes to this file.
"""

import io
import itertools
import re
import sys

import numpy as np
import pandas as pd
import pdfplumber
from scipy.optimize import linear_sum_assignment


# ──────────────────────────────────────────────
# CONSTANTS  — optimised values, do not change without testing
# ──────────────────────────────────────────────
MIN_NUMERIC_CELLS = 2       # a row must have at least this many numbers to be kept
ROLLING_FACTOR    = 3.3       # sensitivity of the rolling-average break (Logic 2)
ROW_TOL           = 3       # max y-distance (pts) for two words to be on the same row
SAFETY_MARGIN     = 1.5     # MULTIPLIED to threshold after clamping
K_MIN_SHARE       = 0.10    # a row-length must appear in >this fraction of rows to qualify for K

# Matches: 1234  1,234  1,234.56  (1,234.56)  -1,234  -  and with trailing %
NUM_RE = re.compile(r"^\(?-?[\d,]+(\.\d+)?\)?$|^-$")


# ──────────────────────────────────────────────
# HELPER: is this cell text a number?
# ──────────────────────────────────────────────
def is_number(text: str) -> bool:
    text = (text or "").strip()
    if text.endswith("%"):
        text = text[:-1].strip()
    return bool(NUM_RE.match(text))


# ──────────────────────────────────────────────
# STEP 1: Group pdfplumber words into rows
# Words with similar `top` coordinates belong to the same row.
# ──────────────────────────────────────────────
def group_into_rows(words, y_tol=ROW_TOL):
    rows = []
    for word in words:
        placed = False
        for row in rows:
            if abs(row[0]["top"] - word["top"]) < y_tol:
                row.append(word)
                placed = True
                break
        if not placed:
            rows.append([word])
    return sorted(rows, key=lambda r: r[0]["top"])


# ──────────────────────────────────────────────
# STEP 2: Estimate gap threshold using rolling-average break
# ──────────────────────────────────────────────
def estimate_threshold(page, rolling_factor=ROLLING_FACTOR, print_debug=True):
    words = page.extract_words()
    rows  = group_into_rows(words)

    gaps    = []
    heights = []

    for row in rows:
        row = sorted(row, key=lambda w: w["x0"])
        for w in row:
            if w.get("height", 0) > 0:
                heights.append(w["height"])
        for i in range(len(row) - 1):
            gap = row[i + 1]["x0"] - row[i]["x1"]
            if gap > 0.1:
                gaps.append(gap)

    if not gaps or not heights:
        if print_debug:
            print("  [threshold] no gaps found — using fallback 3.0")
        return 3.0

    sorted_gaps   = sorted(gaps)
    median_height = float(np.median(heights))

    accepted = [sorted_gaps[0]]
    break_at = None
    for i in range(1, len(sorted_gaps)):
        rolling_avg = float(np.mean(accepted))
        if (sorted_gaps[i] - rolling_avg) > rolling_factor * rolling_avg:
            break_at = i - 1
            break
        accepted.append(sorted_gaps[i])

    if break_at is not None:
        threshold = max(accepted)
        method = "rolling-average break"
    else:
        threshold = float(np.percentile(sorted_gaps, 80))
        method = "percentile fallback"

    if print_debug:
        print(f"median word height is {median_height}")
        print(f"threshold estimated before clamping is {threshold}")

    threshold = max(0.5, min(threshold, 3.0 * median_height)) * SAFETY_MARGIN

    if print_debug:
        print(f"  [threshold] method={method}, value={threshold:.2f}  "
              f"(median_word_height={median_height:.2f})")

    return float(threshold)


# ──────────────────────────────────────────────
# STEP 3: Split one row of words into cells using the threshold
# ──────────────────────────────────────────────
def words_to_cells(row_words, threshold):
    row_words = sorted(row_words, key=lambda w: w["x0"])
    if not row_words:
        return []

    cells     = []
    cur_text  = row_words[0]["text"]
    cur_x0    = row_words[0]["x0"]
    cur_x1    = row_words[0]["x1"]

    for i in range(len(row_words) - 1):
        w   = row_words[i]
        nxt = row_words[i + 1]
        gap = nxt["x0"] - w["x1"]

        if gap < 0.05:
            cur_text += nxt["text"]
            cur_x1    = max(cur_x1, nxt["x1"])
        elif gap <= threshold:
            cur_text += " " + nxt["text"]
            cur_x1    = max(cur_x1, nxt["x1"])
        else:
            cells.append(cur_text.strip())
            cur_text = nxt["text"]
            cur_x0   = nxt["x0"]
            cur_x1   = nxt["x1"]

    cells.append(cur_text.strip())
    return cells


# ──────────────────────────────────────────────
# STEP 3b: words_to_cells but each cell also carries x0 and x1.
# Returns: list of {"text": str, "x0": float, "x1": float}
# ──────────────────────────────────────────────
def words_to_cells_with_coords(row_words: list, threshold: float) -> list:
    row_words = sorted(row_words, key=lambda w: w["x0"])
    if not row_words:
        return []

    def _flush(cur_words: list) -> list:
        if len(cur_words) > 1 and all(is_number(w["text"]) for w in cur_words):
            return [{"text": w["text"], "x0": w["x0"], "x1": w["x1"]}
                    for w in cur_words]
        text = " ".join(w["text"] for w in cur_words)
        return [{"text": text.strip(),
                 "x0": cur_words[0]["x0"],
                 "x1": cur_words[-1]["x1"]}]

    cells     = []
    cur_words = [{"text": row_words[0]["text"],
                  "x0":   float(row_words[0]["x0"]),
                  "x1":   float(row_words[0]["x1"])}]

    for i in range(len(row_words) - 1):
        w   = row_words[i]
        nxt = row_words[i + 1]
        gap = nxt["x0"] - w["x1"]

        if gap < 0.1:
            cur_words[-1]["text"] += nxt["text"]
            cur_words[-1]["x1"]    = max(cur_words[-1]["x1"], float(nxt["x1"]))
        elif gap <= threshold:
            cur_words.append({"text": nxt["text"],
                              "x0":   float(nxt["x0"]),
                              "x1":   float(nxt["x1"])})
        else:
            cells.extend(_flush(cur_words))
            cur_words = [{"text": nxt["text"],
                          "x0":   float(nxt["x0"]),
                          "x1":   float(nxt["x1"])}]

    cells.extend(_flush(cur_words))
    return cells


# ──────────────────────────────────────────────
# STEP 4: Filter rows — keep only "table rows"
# ──────────────────────────────────────────────
def is_table_row(cells, min_numeric=MIN_NUMERIC_CELLS):
    return sum(is_number(c) for c in cells) >= min_numeric


def _is_pure_numeric_cell(text: str) -> bool:
    tokens = text.split()
    return len(tokens) > 1 and all(is_number(t) for t in tokens)

def split_numeric_cells(cells):
    result = []
    for cell in cells:
        if _is_pure_numeric_cell(cell):
            result.extend(cell.split())
        else:
            result.append(cell)
    return result


# ──────────────────────────────────────────────
# STEP 3 (column): Estimate K — the column count for this page.
# ──────────────────────────────────────────────
def estimate_column_count(table_rows: list, print_debug: bool = True) -> int:
    if not table_rows:
        if print_debug:
            print("  [K] no table rows — defaulting K=1")
        return 1

    lengths = [len(row) for row in table_rows]
    total   = len(lengths)
    counts  = {}
    for n in lengths:
        counts[n] = counts.get(n, 0) + 1

    qualifying = [n for n, c in counts.items() if c / total > K_MIN_SHARE]

    if qualifying:
        K      = max(qualifying)
        method = f"largest N with >{K_MIN_SHARE*100:.0f}% share"
    else:
        K      = max(counts, key=counts.get)
        method = "mode fallback (no N exceeded threshold)"
        if print_debug:
            print(f"  [K] WARNING: {method}")

    if print_debug:
        dist = {n: f"{counts[n]}/{total} ({100*counts[n]/total:.0f}%)"
                for n in sorted(counts)}
        print(f"  [K] method={method}, K={K}")
        print(f"  [K] length distribution: {dist}")

    return K


# ──────────────────────────────────────────────
# STEP 4: Build the clean-row training set.
# ──────────────────────────────────────────────
def build_clean_row_training_set(table_rows_coords: list, K: int,
                                  page_number: int = 0,
                                  print_debug: bool = True) -> tuple:
    clean_rows = [row for row in table_rows_coords if len(row) == K]

    training_cells = []
    for row_idx, row in enumerate(clean_rows):
        for cell in row:
            training_cells.append({
                "text"   : cell["text"],
                "x0"     : cell["x0"],
                "x1"     : cell["x1"],
                "center" : (cell["x0"] + cell["x1"]) / 2.0,
                "row_idx": row_idx,
            })

    if print_debug:
        print(f"  [training] Page {page_number}: K={K}, "
              f"total rows={len(table_rows_coords)}, "
              f"clean rows={len(clean_rows)}, "
              f"training cells={len(training_cells)}")

    return clean_rows, training_cells


# ──────────────────────────────────────────────
# STEP 5 helpers
# ──────────────────────────────────────────────
_GAP_RATIO_EPSILON = 0.1

def _cluster_by_coord(training_cells: list, coord: str, K: int) -> list:
    sorted_cells = sorted(training_cells, key=lambda c: c[coord])

    if K == 1 or len(sorted_cells) <= 1:
        return [sorted_cells]

    gaps = []
    for i in range(len(sorted_cells) - 1):
        gap = sorted_cells[i + 1][coord] - sorted_cells[i][coord]
        gaps.append((gap, i))

    split_after = sorted(
        idx for _, idx in sorted(gaps, key=lambda x: x[0], reverse=True)[: K - 1]
    )

    clusters, start = [], 0
    for idx in split_after:
        clusters.append(sorted_cells[start : idx + 1])
        start = idx + 1
    clusters.append(sorted_cells[start:])
    return clusters


def _cluster_metrics(clusters: list, coord: str) -> tuple:
    result_clusters = []
    for cluster in clusters:
        vals = {k: [c[k] for c in cluster] for k in ("x0", "x1", "center")}
        result_clusters.append({
            "cells"         : cluster,
            "anchor"        : float(np.median([c[coord] for c in cluster])),
            "stddev_x0"     : float(np.std(vals["x0"]))     if len(cluster) > 1 else 0.0,
            "stddev_x1"     : float(np.std(vals["x1"]))     if len(cluster) > 1 else 0.0,
            "stddev_center" : float(np.std(vals["center"])) if len(cluster) > 1 else 0.0,
        })

    violations = 0
    for cl in result_clusters:
        row_ids = [c["row_idx"] for c in cl["cells"]]
        if len(row_ids) != len(set(row_ids)):
            violations += 1

    if len(result_clusters) <= 1:
        gap_ratio = float("inf")
    else:
        between_gaps = []
        for i in range(len(result_clusters) - 1):
            max_left  = max(c[coord] for c in result_clusters[i]["cells"])
            min_right = min(c[coord] for c in result_clusters[i + 1]["cells"])
            between_gaps.append(min_right - max_left)

        within_maxes = []
        for cl in result_clusters:
            if len(cl["cells"]) > 1:
                sv = sorted(c[coord] for c in cl["cells"])
                within_maxes.append(max(sv[j + 1] - sv[j] for j in range(len(sv) - 1)))

        max_within = max(within_maxes) if within_maxes else 0.0
        gap_ratio  = min(between_gaps) / max(max_within, _GAP_RATIO_EPSILON)

    return result_clusters, violations, gap_ratio


# ──────────────────────────────────────────────
# STEP 5: Try three clusterings (x0, x1, center) and return metrics.
# ──────────────────────────────────────────────
def try_three_clusterings(training_cells: list, K: int,
                           print_debug: bool = True) -> dict:
    results = {}
    for coord in ("x0", "x1", "center"):
        clusters                      = _cluster_by_coord(training_cells, coord, K)
        result_clusters, viol, gratio = _cluster_metrics(clusters, coord)
        results[coord] = {
            "clusters"  : result_clusters,
            "violations": viol,
            "gap_ratio" : gratio,
        }

    if print_debug:
        print(f"  [step5] coordinate | violations | gap_ratio")
        for coord in ("x0", "x1", "center"):
            v = results[coord]["violations"]
            g = results[coord]["gap_ratio"]
            g_str = f"{g:.2f}" if g != float("inf") else "inf"
            print(f"  [step5] {coord:<10} | {v:<10} | {g_str}")

    return results


# ──────────────────────────────────────────────
# STEP 6: Primary path — pick a single global coordinate.
# ──────────────────────────────────────────────
def pick_global_coordinate(clustering_results: dict,
                            print_debug: bool = True):
    zero_viol = {
        coord: data
        for coord, data in clustering_results.items()
        if data["violations"] == 0
    }

    if not zero_viol:
        if print_debug:
            print("  [step6] no zero-violation coordinate — falling back to Step 7")
        return None

    best_coord = max(zero_viol, key=lambda c: zero_viol[c]["gap_ratio"])
    best_data  = zero_viol[best_coord]
    anchors    = sorted(cl["anchor"] for cl in best_data["clusters"])

    if print_debug:
        anchors_str = [f"{a:.1f}" for a in anchors]
        print(f"  [step6] using global coordinate: {best_coord}, "
              f"gap_ratio={best_data['gap_ratio']:.2f}, "
              f"anchors: {anchors_str}")

    return best_coord, anchors


# ──────────────────────────────────────────────
# STEP 7 helper
# ──────────────────────────────────────────────
def _fallback_single_coord(clustering_results: dict) -> list:
    best_coord = min(
        clustering_results,
        key=lambda c: (clustering_results[c]["violations"],
                       -clustering_results[c]["gap_ratio"]),
    )
    data = clustering_results[best_coord]
    return [
        {
            "coord" : best_coord,
            "anchor": cl["anchor"],
            "stddev": max(cl[f"stddev_{best_coord}"], _GAP_RATIO_EPSILON),
        }
        for cl in data["clusters"]
    ]


# ──────────────────────────────────────────────
# STEP 7: Fallback path — try all 3^K coordinate combinations.
# ──────────────────────────────────────────────
def fallback_path(clustering_results: dict, clean_rows: list, K: int,
                  print_debug: bool = True) -> list:
    coords = ("x0", "x1", "center")

    for coord in coords:
        n = len(clustering_results[coord]["clusters"])
        if n != K:
            if print_debug:
                print(f"  [step7] WARNING: {coord} has {n} clusters, expected {K}; "
                      f"using Step-5 best")
            return _fallback_single_coord(clustering_results)

    n_combos = 3 ** K
    if n_combos > 10_000 and print_debug:
        print(f"  [step7] WARNING: 3^{K}={n_combos} combinations is large; "
              f"this may be slow")

    valid_combos = []
    for combo in itertools.product(coords, repeat=K):
        anchors = [
            clustering_results[coord]["clusters"][col_i]["anchor"]
            for col_i, coord in enumerate(combo)
        ]
        if all(anchors[i] < anchors[i + 1] for i in range(len(anchors) - 1)):
            valid_combos.append((combo, anchors))

    if not valid_combos:
        if print_debug:
            print(f"  [step7] no monotone combinations found; using Step-5 best")
        return _fallback_single_coord(clustering_results)

    if print_debug:
        print(f"  [step7] {n_combos} combinations → "
              f"{len(valid_combos)} survive monotone pruning")

    best_cost        = float("inf")
    best_anchor_info = None

    for combo, anchors in valid_combos:
        stddevs = [
            max(clustering_results[coord]["clusters"][col_i][f"stddev_{coord}"],
                _GAP_RATIO_EPSILON)
            for col_i, coord in enumerate(combo)
        ]

        total_cost = 0.0
        for row in clean_rows:
            if not row:
                continue
            n_cells     = len(row)
            cost_matrix = np.zeros((n_cells, K))
            for j, cell in enumerate(row):
                cell_center = (cell["x0"] + cell["x1"]) / 2.0
                cell_vals   = {"x0": cell["x0"], "x1": cell["x1"],
                               "center": cell_center}
                for col_i, (coord, anchor, stddev) in enumerate(
                    zip(combo, anchors, stddevs)
                ):
                    cost_matrix[j, col_i] = (
                        abs(cell_vals[coord] - anchor) / stddev
                    )
            row_ind, col_ind = linear_sum_assignment(cost_matrix)
            total_cost += cost_matrix[row_ind, col_ind].sum()

        if total_cost < best_cost:
            best_cost        = total_cost
            best_anchor_info = [
                {
                    "coord" : combo[col_i],
                    "anchor": anchors[col_i],
                    "stddev": stddevs[col_i],
                }
                for col_i in range(K)
            ]

    if print_debug:
        anchors_str = [
            f"{a['anchor']:.1f}({a['coord']})" for a in best_anchor_info
        ]
        print(f"  [step7] best combo cost={best_cost:.2f}, "
              f"anchors: {anchors_str}")

    return best_anchor_info


# ──────────────────────────────────────────────
# STEP 8a: Assign one row to K column slots via Hungarian algorithm.
# ──────────────────────────────────────────────
def assign_row_to_columns(row_cells: list, anchor_info: list, K: int) -> list:
    n = len(row_cells)

    if n == 0:
        return [""] * K

    if n > K:
        return [cell["text"] for cell in row_cells]

    cost_matrix = np.zeros((n, K))
    for j, cell in enumerate(row_cells):
        cell_center = (cell["x0"] + cell["x1"]) / 2.0
        cell_vals   = {"x0": cell["x0"], "x1": cell["x1"], "center": cell_center}
        for col_i, ai in enumerate(anchor_info):
            cost_matrix[j, col_i] = (
                abs(cell_vals[ai["coord"]] - ai["anchor"]) / ai["stddev"]
            )

    row_ind, col_ind = linear_sum_assignment(cost_matrix)

    result = [""] * K
    for j, col_i in zip(row_ind, col_ind):
        result[col_i] = row_cells[j]["text"]
    return result


# ──────────────────────────────────────────────
# STEP 8b: Assign ALL table rows for a page.
# ──────────────────────────────────────────────
def assign_all_rows(table_rows_coords: list, anchor_info: list, K: int,
                    print_debug: bool = True) -> tuple:
    aligned_rows  = []
    n_passthrough = 0

    for row in table_rows_coords:
        assigned = assign_row_to_columns(row, anchor_info, K)
        if len(assigned) > K:
            n_passthrough += 1
        aligned_rows.append(assigned)

    if print_debug:
        print(f"  [step8] {len(aligned_rows)} rows assigned, "
              f"{n_passthrough} passed through untouched (>{K} cells)")

    return aligned_rows, n_passthrough


# ──────────────────────────────────────────────
# STEP 9: Wire all steps together for one page.
# ──────────────────────────────────────────────
def process_page(page, page_number, print_debug: bool = True) -> tuple:
    if print_debug:
        print(f"\n── Page {page_number} ──")

    threshold = estimate_threshold(page, print_debug=print_debug)

    words           = page.extract_words()
    raw_rows        = group_into_rows(words)
    all_rows_coords = [words_to_cells_with_coords(row, threshold)
                       for row in raw_rows]

    if print_debug:
        print(f"  [rows] total rows on page: {len(all_rows_coords)}")

    table_rows_coords = [
        row for row in all_rows_coords
        if is_table_row([cell["text"] for cell in row])
    ]

    if print_debug:
        print(f"  [rows] table rows kept (>= {MIN_NUMERIC_CELLS} numeric cells): "
              f"{len(table_rows_coords)}")

    if not table_rows_coords:
        if print_debug:
            print(f"  [rows] no table rows — skipping page")
        return [], 0

    K = estimate_column_count(table_rows_coords, print_debug=print_debug)

    clean_rows, training_cells = build_clean_row_training_set(
        table_rows_coords, K, page_number=page_number, print_debug=print_debug
    )

    if not training_cells:
        if print_debug:
            print(f"  [training] no training cells — outputting rows as-is")
        return [[c["text"] for c in row] for row in table_rows_coords], 0

    clustering_results = try_three_clusterings(
        training_cells, K, print_debug=print_debug
    )

    primary = pick_global_coordinate(clustering_results, print_debug=print_debug)

    if primary is not None:
        coord, anchors = primary
        anchor_info = [
            {"coord": coord, "anchor": a, "stddev": 1.0}
            for a in anchors
        ]
        path_used = "primary"
    else:
        anchor_info = fallback_path(
            clustering_results, clean_rows, K, print_debug=print_debug
        )
        path_used = "fallback"

    aligned_rows, n_passthrough = assign_all_rows(
        table_rows_coords, anchor_info, K, print_debug=print_debug
    )

    if print_debug:
        print(f"  [summary] Page {page_number}: K={K}, path={path_used}, "
              f"{len(aligned_rows)} rows written, "
              f"{n_passthrough} passed through untouched")

    return aligned_rows, n_passthrough


# ──────────────────────────────────────────────
# PUBLIC API — called by the web app
# ──────────────────────────────────────────────
def extract_to_bytes(
    pdf_bytes: bytes,
    page_list: list,
    print_debug: bool = False,
) -> bytes:
    """Extract tables from a PDF (as raw bytes) and return an Excel workbook as bytes.

    Args:
        pdf_bytes   : raw PDF file content
        page_list   : 1-indexed list of page numbers to extract
        print_debug : set True to print per-page debug output to stdout

    Returns:
        Excel file as bytes (in-memory, nothing written to disk)

    Raises:
        ValueError  : if no table rows are found on any requested page
    """
    buf            = io.BytesIO()
    sheets_written = 0

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            total_pages = len(pdf.pages)

            for page_number in page_list:
                if page_number < 1 or page_number > total_pages:
                    if print_debug:
                        print(f"  SKIP page {page_number} — out of range "
                              f"(PDF has {total_pages} pages)")
                    continue

                page = pdf.pages[page_number - 1]
                aligned_rows, _ = process_page(page, page_number,
                                               print_debug=print_debug)

                if not aligned_rows:
                    if print_debug:
                        print(f"  SKIP page {page_number} — no table rows found")
                    continue

                df = pd.DataFrame(aligned_rows)
                df.to_excel(writer, sheet_name=f"Page_{page_number}",
                            index=False, header=False)
                sheets_written += 1

    if sheets_written == 0:
        raise ValueError(
            "No table rows were found on any of the requested pages. "
            "Try different page numbers or check that the PDF contains numeric tables."
        )

    buf.seek(0)
    return buf.read()
