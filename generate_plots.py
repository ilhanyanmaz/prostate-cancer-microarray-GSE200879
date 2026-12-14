"""Generate PCA and Heatmap figures for GSE200879 (Prostate Cancer: Tumor vs Normal)."""

import csv
import gzip
import os
import tempfile
from pathlib import Path

os.environ.setdefault("MPLCONFIGDIR", str(Path(tempfile.gettempdir()) / "mplconfig"))

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.colors import ListedColormap
import numpy as np
import pandas as pd
from scipy.cluster.hierarchy import leaves_list, linkage
from sklearn.decomposition import PCA
from sklearn.preprocessing import StandardScaler

BASE_DIR = Path(__file__).resolve().parent
MATRIX_PATH = BASE_DIR / "GSE200879_series_matrix.txt.gz"
TOP_TABLE_PATH = BASE_DIR / "GSE200879.top.table.tsv"

SELECTED_GENES = [
    # Upregulated (5)
    ("GSHG0014815", "HPN"),
    ("GSHG0019461", "SIM2"),
    ("GSHG0033965", "ARHGEF38"),
    ("GSHG0011826", "NETO2"),
    ("GSHG0006575", "BICD1"),
    # Downregulated (5)
    ("GSHG0010384", "DUOXA1"),
    ("GSHG0020690", "STAC"),
    ("GSHG0017064", "C2orf88"),
    ("GSHG0007496", "KRT4"),
    ("GSHG0000487", "CYP4B1"),
]


def load_series_matrix(path: Path) -> tuple[pd.DataFrame, dict[str, str]]:
    """Parse GSE200879 series matrix gz file and return (expression_df, gsm_to_group)."""
    sample_ids: list[str] = []
    tissue_values: list[str] = []
    table_lines: list[list[str]] = []
    in_table = False

    with gzip.open(path, "rt", encoding="utf-8", errors="replace") as fh:
        reader = csv.reader(fh, delimiter="\t")
        for row in reader:
            if not row:
                continue
            tag = row[0]
            if tag == "!Sample_geo_accession":
                sample_ids = [val.strip() for val in row[1:]]
            elif tag == "!Sample_characteristics_ch1" and any(
                val.strip().lower().startswith("tissue:") for val in row[1:]
            ):
                tissue_values = [val.strip().lower() for val in row[1:]]
            elif tag == "!series_matrix_table_begin":
                in_table = True
                continue
            elif tag == "!series_matrix_table_end":
                break
            elif in_table:
                table_lines.append(row)

    if len(sample_ids) != 137 or len(tissue_values) != 137:
        raise ValueError(
            f"Unexpected sample metadata count: ids={len(sample_ids)}, tissues={len(tissue_values)}"
        )

    gsm_to_group: dict[str, str] = {}
    for gsm, tissue in zip(sample_ids, tissue_values):
        if "normal prostate" in tissue:
            gsm_to_group[gsm] = "Normal"
        elif "tumor" in tissue:
            gsm_to_group[gsm] = "Tumor"
        else:
            raise ValueError(f"Unexpected tissue label for {gsm}: {tissue}")

    normal_count = sum(1 for v in gsm_to_group.values() if v == "Normal")
    tumor_count = sum(1 for v in gsm_to_group.values() if v == "Tumor")
    assert len(gsm_to_group) == 137, f"Expected 137 samples, got {len(gsm_to_group)}"
    assert tumor_count == 128, f"Expected 128 Tumor samples, got {tumor_count}"
    assert normal_count == 9, f"Expected 9 Normal samples, got {normal_count}"

    header = table_lines[0]
    df = pd.DataFrame(table_lines[1:], columns=header).set_index("ID_REF")
    df = df.apply(pd.to_numeric, errors="coerce").dropna(axis=0, how="any")
    return df, gsm_to_group


def verify_selected_genes(expr_df: pd.DataFrame, top_table_path: Path) -> None:
    """Ensure all 10 selected probe IDs exist in expression matrix and match Gene.Symbol."""
    top_df = pd.read_csv(top_table_path, sep="\t", dtype=str).set_index("ID")
    for probe_id, expected_sym in SELECTED_GENES:
        if probe_id not in expr_df.index:
            raise KeyError(f"Probe ID {probe_id} ({expected_sym}) missing from series matrix.")
        if probe_id not in top_df.index:
            raise KeyError(f"Probe ID {probe_id} ({expected_sym}) missing from top table.")
        actual_sym = str(top_df.loc[probe_id, "Gene.Symbol"]).strip()
        if actual_sym != expected_sym:
            raise ValueError(
                f"Symbol mismatch for {probe_id}: expected {expected_sym}, got {actual_sym}"
            )


def generate_pca_plot(expr_df: pd.DataFrame, gsm_to_group: dict[str, str], out_path: Path) -> None:
    """Create 2D PCA scatter plot of Tumor vs Normal samples."""
    samples = list(expr_df.columns)
    labels = np.array([gsm_to_group[s] for s in samples])

    X = expr_df.T.values  # (137 samples, N probes)
    X_scaled = StandardScaler().fit_transform(X)
    pca = PCA(n_components=2, random_state=42)
    coords = pca.fit_transform(X_scaled)

    pc1_var = pca.explained_variance_ratio_[0] * 100
    pc2_var = pca.explained_variance_ratio_[1] * 100
    print(f"PCA explained variance: PC1={pc1_var:.2f}%, PC2={pc2_var:.2f}%")

    fig, ax = plt.subplots(figsize=(8, 6), dpi=300)

    tumor_mask = labels == "Tumor"
    normal_mask = labels == "Normal"

    ax.scatter(
        coords[tumor_mask, 0],
        coords[tumor_mask, 1],
        c="#1b9e77",
        s=55,
        alpha=0.85,
        edgecolors="white",
        linewidths=0.6,
        label=f"Tumor (n={tumor_mask.sum()})",
        zorder=3,
    )
    ax.scatter(
        coords[normal_mask, 0],
        coords[normal_mask, 1],
        c="#7570b3",
        s=95,
        alpha=0.95,
        edgecolors="white",
        linewidths=0.9,
        label=f"Normal (n={normal_mask.sum()})",
        zorder=5,
    )

    ax.set_xlabel(f"PC1 ({pc1_var:.1f}%)", fontsize=11, fontweight="bold")
    ax.set_ylabel(f"PC2 ({pc2_var:.1f}%)", fontsize=11, fontweight="bold")
    ax.set_title("GSE200879 – PCA (Tumor vs Normal)", fontsize=13, fontweight="bold", pad=12)
    ax.grid(True, linestyle="--", alpha=0.35, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=True, facecolor="white", edgecolor="#cccccc", fontsize=10, loc="best")

    plt.tight_layout()
    fig.savefig(out_path, dpi=300)
    plt.close(fig)


def _cluster_columns(sub_df: pd.DataFrame) -> list[str]:
    """Order columns within a sample group using hierarchical clustering."""
    if sub_df.shape[1] <= 2:
        return list(sub_df.columns)
    link = linkage(sub_df.T.values, method="ward")
    return [sub_df.columns[i] for i in leaves_list(link)]


def generate_heatmap_plot(
    expr_df: pd.DataFrame, gsm_to_group: dict[str, str], out_path: Path
) -> None:
    """Create Z-score normalized heatmap for the 10 selected genes (Normal left, Tumor right)."""
    probe_ids = [p for p, _ in SELECTED_GENES]
    gene_symbols = [s for _, s in SELECTED_GENES]

    sub = expr_df.loc[probe_ids].copy()
    # Row-wise Z-score normalization
    row_means = sub.mean(axis=1)
    row_stds = sub.std(axis=1, ddof=0).replace(0, 1.0)
    z_df = sub.sub(row_means, axis=0).div(row_stds, axis=0)

    normal_cols = [c for c in z_df.columns if gsm_to_group[c] == "Normal"]
    tumor_cols = [c for c in z_df.columns if gsm_to_group[c] == "Tumor"]
    ordered_cols = _cluster_columns(z_df[normal_cols]) + _cluster_columns(z_df[tumor_cols])
    z_ordered = z_df[ordered_cols]

    n_normal = len(normal_cols)
    n_total = len(ordered_cols)

    fig = plt.figure(figsize=(12, 6.2), dpi=300)
    gs = fig.add_gridspec(
        nrows=2,
        ncols=2,
        height_ratios=[0.07, 1.0],
        width_ratios=[1.0, 0.025],
        hspace=0.04,
        wspace=0.03,
    )

    ax_top = fig.add_subplot(gs[0, 0])
    ax_heat = fig.add_subplot(gs[1, 0])
    ax_cbar = fig.add_subplot(gs[1, 1])

    # Top group bar: 0 = Normal (#7570b3), 1 = Tumor (#1b9e77)
    group_codes = np.array([[0] * n_normal + [1] * len(tumor_cols)])
    bar_cmap = ListedColormap(["#7570b3", "#1b9e77"])
    ax_top.imshow(group_codes, aspect="auto", cmap=bar_cmap, interpolation="nearest")
    ax_top.axvline(n_normal - 0.5, color="white", linewidth=2.0)
    ax_top.set_xticks([])
    ax_top.set_yticks([])
    for spine in ax_top.spines.values():
        spine.set_visible(False)

    # Group labels centered above annotation bar
    ax_top.text(
        (n_normal - 1) / 2,
        -0.75,
        f"Normal (n={n_normal})",
        ha="center",
        va="bottom",
        fontsize=10,
        fontweight="bold",
        color="#4b4682",
    )
    ax_top.text(
        n_normal + (len(tumor_cols) - 1) / 2,
        -0.75,
        f"Tumor (n={len(tumor_cols)})",
        ha="center",
        va="bottom",
        fontsize=10,
        fontweight="bold",
        color="#127053",
    )

    # Main heatmap
    im = ax_heat.imshow(
        z_ordered.values,
        aspect="auto",
        cmap="RdBu_r",
        vmin=-2.5,
        vmax=2.5,
        interpolation="nearest",
    )
    # Separator between Normal and Tumor blocks, and between 5 Up and 5 Down genes
    ax_heat.axvline(n_normal - 0.5, color="white", linewidth=2.2)
    ax_heat.axhline(4.5, color="white", linewidth=1.8, linestyle="--")

    ax_heat.set_yticks(range(len(gene_symbols)))
    ax_heat.set_yticklabels(gene_symbols, fontsize=10.5, fontweight="bold")
    ax_heat.set_xticks([])
    ax_heat.set_xlabel(
        f"Doku Örnekleri (Toplam {n_total} GSM: Sol = 9 Normal, Sağ = 128 Tumor)",
        fontsize=10.5,
        fontweight="bold",
        labelpad=8,
    )
    for spine in ax_heat.spines.values():
        spine.set_edgecolor("#cccccc")

    # Colorbar
    cbar = fig.colorbar(im, cax=ax_cbar)
    cbar.set_label("Z-score", fontsize=10.5, fontweight="bold", labelpad=8)

    # Legend in top-right area
    normal_patch = mpatches.Patch(color="#7570b3", label=f"Normal (n={n_normal})")
    tumor_patch = mpatches.Patch(color="#1b9e77", label=f"Tumor (n={len(tumor_cols)})")
    fig.legend(
        handles=[normal_patch, tumor_patch],
        loc="upper right",
        bbox_to_anchor=(0.98, 0.98),
        frameon=True,
        facecolor="white",
        edgecolor="#cccccc",
        fontsize=9.5,
    )

    fig.suptitle(
        "GSE200879 – En Önemli 10 Genin Heatmap (Isı Haritası) Profili",
        fontsize=13,
        fontweight="bold",
        y=0.98,
    )

    fig.subplots_adjust(left=0.11, right=0.90, top=0.85, bottom=0.10)
    fig.savefig(out_path, dpi=300)
    plt.close(fig)


def main() -> None:
    expr_df, gsm_to_group = load_series_matrix(MATRIX_PATH)
    verify_selected_genes(expr_df, TOP_TABLE_PATH)
    print(
        f"Loaded matrix: {expr_df.shape[0]} probes x {expr_df.shape[1]} samples "
        f"(Tumor={sum(v == 'Tumor' for v in gsm_to_group.values())}, "
        f"Normal={sum(v == 'Normal' for v in gsm_to_group.values())})"
    )
    generate_pca_plot(expr_df, gsm_to_group, BASE_DIR / "pca.png")
    generate_heatmap_plot(expr_df, gsm_to_group, BASE_DIR / "heatmap.png")
    print("Saved pca.png and heatmap.png successfully.")


if __name__ == "__main__":
    main()
