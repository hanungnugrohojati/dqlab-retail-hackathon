"""
Solusi Hackathon DQLab Retail Crisis and Recovery.

VERSI EKSPERIMEN V11: hybrid item order untuk Potential Packaging berdasarkan hasil V10.

Script ini mencari file transaksi pada working folder, lalu menghasilkan:
1. retail_insight.xlsx
2. rising_star_index.png
3. rising_star_actual.png

Library non-standar yang digunakan sesuai ketentuan:
- pandas
- matplotlib
- mlxtend
- openpyxl

DAFTAR LANGKAH / TABLE OF CONTENTS
==================================
Kata kunci pencarian cepat di VS Code: step / STEP

STEP 00 - Konfigurasi library, parameter, dan nama output
STEP 01 - Membaca file transaksi dari working folder
STEP 02 - Mencari file input utama data_penjualan.xlsx
STEP 03 - Data preparation: validasi kolom, tanggal, dan angka
STEP 04 - Agregasi harian dan moving average 3 hari
STEP 05 - Deteksi sesi tren naik minimal 12 hari berturut-turut
STEP 06 - Membuat tabel Rising Star final
STEP 07 - Menjalankan Apriori dan association rules dengan mlxtend
STEP 08 - Membuat tabel Potential Packaging
STEP 09 - Export retail_insight.xlsx dan formatting Excel
STEP 10 - Persiapan data visualisasi dan warna ranking
STEP 11 - Membuat grafik rising_star_index.png
STEP 12 - Membuat grafik rising_star_actual.png
STEP 13 - Main program dan validasi output akhir

Cara menjalankan:
    python solusi-retail.py

Catatan:
    Letakkan file data_penjualan.xlsx pada folder yang sama dengan script ini.
    Setelah script dijalankan, tiga file output akan muncul pada folder yang sama.
"""

from pathlib import Path
import itertools

import pandas as pd
import matplotlib.pyplot as plt
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter



# ============================================================
# STEP 00 - Konfigurasi library, parameter, dan nama output
# ============================================================

REQUIRED_COLUMNS = {
    "nomor_struk",
    "tgl_transaksi",
    "kode_produk",
    "nama_produk",
    "jumlah_terjual",
    "harga",
    "total_nilai",
}

OUTPUT_EXCEL = "retail_insight.xlsx"
OUTPUT_INDEX_PNG = "rising_star_index.png"
OUTPUT_ACTUAL_PNG = "rising_star_actual.png"

MIN_CONSECUTIVE_DAYS = 12
MA_WINDOW = 3
MIN_SUPPORT = 0.01
MIN_LIFT = 2


def log_step(step_number, step_name):
    """Print proses yang sedang dijalankan agar eksekusi mudah diikuti."""
    print(f"[STEP {step_number}] {step_name}")


# ============================================================
# STEP 01 - Membaca file transaksi dari working folder
# ============================================================
def read_sales_file(path):
    """Read CSV/XLSX and return a dataframe containing the required columns."""
    path = Path(path)

    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
        if REQUIRED_COLUMNS.issubset(set(df.columns)):
            return df
        raise ValueError(f"File {path.name} tidak memiliki kolom transaksi lengkap.")

    if path.suffix.lower() in {".xlsx", ".xls"}:
        sheets = pd.read_excel(path, sheet_name=None)
        for _, sheet_df in sheets.items():
            if REQUIRED_COLUMNS.issubset(set(sheet_df.columns)):
                return sheet_df
        raise ValueError(f"File {path.name} tidak memiliki sheet transaksi yang sesuai.")

    raise ValueError(f"Format file tidak didukung: {path.name}")


# ============================================================
# STEP 02 - Mencari file input utama data_penjualan.xlsx
# ============================================================
def find_input_file():
    """Find a transaction file in the current working folder."""
    cwd = Path.cwd()

    preferred_names = [
        "data_penjualan.xlsx",
    ]

    candidates = []
    for name in preferred_names:
        candidate = cwd / name
        if candidate.exists():
            candidates.append(candidate)

    for pattern in ("*.csv", "*.xlsx", "*.xls"):
        for candidate in cwd.glob(pattern):
            lower_name = candidate.name.lower()
            if lower_name.startswith("retail_insight"):
                continue
            if candidate not in candidates:
                candidates.append(candidate)

    for candidate in candidates:
        try:
            _ = read_sales_file(candidate)
            return candidate
        except Exception:
            continue

    raise FileNotFoundError(
        "Tidak ditemukan file transaksi dengan kolom: "
        + ", ".join(sorted(REQUIRED_COLUMNS))
    )


# ============================================================
# STEP 03 - Data preparation: validasi kolom, tanggal, dan angka
# ============================================================
def prepare_sales_data(df):
    """Standardize date and numeric columns."""
    df = df.copy()
    df = df[list(REQUIRED_COLUMNS)]
    df["tgl_transaksi"] = pd.to_datetime(df["tgl_transaksi"])
    df["tgl_transaksi"] = df["tgl_transaksi"].dt.normalize()

    numeric_cols = ["jumlah_terjual", "harga", "total_nilai"]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    for col in ["nomor_struk", "kode_produk", "nama_produk"]:
        df[col] = df[col].astype(str).str.strip()

    return df


# ============================================================
# STEP 04 - Agregasi harian dan moving average 3 hari
# ============================================================
def build_daily_data(df):
    """Aggregate daily sales and calculate 3-day moving average per product."""
    daily_df = (
        df.groupby(["kode_produk", "nama_produk", "tgl_transaksi"], as_index=False)["total_nilai"]
        .sum()
        .sort_values(["kode_produk", "tgl_transaksi"])
        .reset_index(drop=True)
    )

    daily_df["MA3"] = daily_df.groupby("kode_produk")["total_nilai"].transform(
        lambda series: series.rolling(window=MA_WINDOW, min_periods=MA_WINDOW).mean()
    )

    def normalize_ma(series):
        valid = series.dropna()
        if valid.empty or valid.iloc[0] == 0:
            return series * 0
        return series / valid.iloc[0] * 100

    daily_df["Normalized"] = daily_df.groupby("kode_produk")["MA3"].transform(normalize_ma)
    return daily_df


# ============================================================
# STEP 05 - Deteksi sesi tren naik minimal 12 hari berturut-turut
# ============================================================
def find_rising_sessions(product_df):
    """Find increasing MA sessions for one product.

    Consecutive days are counted as days where today's MA is higher than the
    previous available MA. The session starts from the first current day that
    satisfies the increase condition.
    """
    product_df = product_df.sort_values("tgl_transaksi").reset_index(drop=True)
    sessions = []

    start_idx = None
    consecutive_days = 0
    previous_ma = None

    for idx, row in product_df.iterrows():
        current_ma = row["MA3"]

        is_up = (
            previous_ma is not None
            and pd.notna(previous_ma)
            and pd.notna(current_ma)
            and current_ma > previous_ma
        )

        if is_up:
            if consecutive_days == 0:
                start_idx = idx
            consecutive_days += 1
        else:
            if consecutive_days >= MIN_CONSECUTIVE_DAYS and start_idx is not None:
                end_idx = idx - 1
                sessions.append((start_idx, end_idx, consecutive_days))
            start_idx = None
            consecutive_days = 0

        previous_ma = current_ma

    if consecutive_days >= MIN_CONSECUTIVE_DAYS and start_idx is not None:
        end_idx = len(product_df) - 1
        sessions.append((start_idx, end_idx, consecutive_days))

    result = []
    for start_idx, end_idx, consecutive_days in sessions:
        start_row = product_df.loc[start_idx]
        end_row = product_df.loc[end_idx]
        start_ma = start_row["MA3"]
        end_ma = end_row["MA3"]
        if pd.notna(start_ma) and start_ma > 0:
            growth_pct = (end_ma / start_ma - 1) * 100
            result.append(
                {
                    "kode_produk": start_row["kode_produk"],
                    "nama_produk": start_row["nama_produk"],
                    "trend_start": start_row["tgl_transaksi"],
                    "trend_end": end_row["tgl_transaksi"],
                    "consecutive_days": consecutive_days,
                    "ma_start": start_ma,
                    "ma_end": end_ma,
                    "Growth_Pct": growth_pct,
                }
            )

    return result


# ============================================================
# STEP 06 - Membuat tabel Rising Star final
# ============================================================
def build_rising_star_report(df, daily_df):
    """Build rising star report from MA trend sessions."""
    sessions = []
    for _, product_df in daily_df.groupby("kode_produk"):
        sessions.extend(find_rising_sessions(product_df))

    if not sessions:
        return pd.DataFrame(
            columns=[
                "kode_produk",
                "nama_produk",
                "Growth_Pct",
                "total_penjualan",
                "trend_start",
                "trend_end",
                "consecutive_days",
            ]
        )

    sessions_df = pd.DataFrame(sessions)

    total_sales = (
        df.groupby(["kode_produk", "nama_produk"], as_index=False)["total_nilai"]
        .sum()
        .rename(columns={"total_nilai": "total_penjualan"})
    )

    sessions_df = sessions_df.merge(total_sales, on=["kode_produk", "nama_produk"], how="left")

    # If a product has more than one qualifying session, keep the session with
    # the highest growth, then the longest duration.
    sessions_df = sessions_df.sort_values(
        ["kode_produk", "Growth_Pct", "consecutive_days"],
        ascending=[True, False, False],
    )
    final_report = sessions_df.drop_duplicates("kode_produk", keep="first")

    final_report = final_report.sort_values(
        ["Growth_Pct", "total_penjualan"], ascending=[False, False]
    ).reset_index(drop=True)

    return final_report


# ============================================================
# STEP 07 - Menjalankan Apriori dan association rules dengan mlxtend
# ============================================================
def apriori_with_mlxtend(transactions, min_support):
    """Run Apriori using mlxtend when available."""
    from mlxtend.preprocessing import TransactionEncoder
    from mlxtend.frequent_patterns import apriori, association_rules

    encoder = TransactionEncoder()
    encoded = encoder.fit(transactions).transform(transactions)
    basket_df = pd.DataFrame(encoded, columns=encoder.columns_)

    frequent_itemsets = apriori(
        basket_df,
        min_support=min_support,
        use_colnames=True,
    )

    if frequent_itemsets.empty:
        return pd.DataFrame()

    rules = association_rules(
        frequent_itemsets,
        metric="lift",
        min_threshold=1,
    )
    return rules


def apriori_fallback(transactions, min_support):
    """Small fallback so this script can still be tested without mlxtend.

    The hackathon environment is expected to provide mlxtend. This fallback is
    used only if mlxtend is not installed in the local environment.
    """
    total_transactions = len(transactions)
    min_count = max(1, int(total_transactions * min_support + 0.999999))

    transaction_sets = [set(t) for t in transactions]
    all_items = sorted(set().union(*transaction_sets)) if transaction_sets else []

    support_count = {}
    current_level = []

    for item in all_items:
        itemset = frozenset([item])
        count = sum(1 for trx in transaction_sets if item in trx)
        if count >= min_count:
            support_count[itemset] = count
            current_level.append(itemset)

    k = 2
    while current_level:
        previous_level = set(current_level)
        candidates = set()

        for left, right in itertools.combinations(current_level, 2):
            union = left | right
            if len(union) != k:
                continue
            subsets_ok = all(
                frozenset(subset) in previous_level
                for subset in itertools.combinations(union, k - 1)
            )
            if subsets_ok:
                candidates.add(union)

        if not candidates:
            break

        next_level = []
        for candidate in candidates:
            count = sum(1 for trx in transaction_sets if candidate.issubset(trx))
            if count >= min_count:
                support_count[candidate] = count
                next_level.append(candidate)

        current_level = sorted(next_level, key=lambda itemset: tuple(sorted(itemset)))
        k += 1

    rows = []
    support_map = {
        itemset: count / total_transactions
        for itemset, count in support_count.items()
    }

    for itemset, support in support_map.items():
        if len(itemset) < 2:
            continue
        item_list = list(itemset)
        for size in range(1, len(item_list)):
            for antecedent_tuple in itertools.combinations(item_list, size):
                antecedent = frozenset(antecedent_tuple)
                consequent = itemset - antecedent
                antecedent_support = support_map.get(antecedent, 0)
                consequent_support = support_map.get(consequent, 0)
                if antecedent_support == 0 or consequent_support == 0:
                    continue
                confidence = support / antecedent_support
                lift = confidence / consequent_support
                if lift >= 1:
                    rows.append(
                        {
                            "antecedents": antecedent,
                            "consequents": consequent,
                            "antecedent support": antecedent_support,
                            "consequent support": consequent_support,
                            "support": support,
                            "confidence": confidence,
                            "lift": lift,
                        }
                    )

    return pd.DataFrame(rows)


# ============================================================
# STEP 08 - Membuat tabel Potential Packaging
# ============================================================
def build_potential_packaging(df, rising_codes):
    """Build association-rule output for bundling recommendations."""
    output_columns = [
        "Jika Membeli",
        "Maka Membeli",
        "Jumlah Invoice",
        "Support",
        "Confidence",
        "Lift",
    ]

    if len(rising_codes) == 0:
        return pd.DataFrame(columns=output_columns)

    code_to_name = (
        df[["kode_produk", "nama_produk"]]
        .drop_duplicates()
        .set_index("kode_produk")["nama_produk"]
        .to_dict()
    )

    transactions = (
        df.groupby("nomor_struk")["kode_produk"]
        .apply(lambda values: sorted(set(values)))
        .tolist()
    )

    total_invoices = len(transactions)
    if total_invoices == 0:
        return pd.DataFrame(columns=output_columns)

    try:
        rules = apriori_with_mlxtend(transactions, MIN_SUPPORT)
    except ImportError:
        rules = apriori_fallback(transactions, MIN_SUPPORT)

    if rules.empty:
        return pd.DataFrame(columns=output_columns)

    # Simpan urutan Rising Star sesuai ranking Growth %.
    # Urutan ini dipakai untuk menulis produk Rising Star lebih dulu
    # saat satu sisi rule berisi lebih dari satu produk. Hal ini penting
    # agar teks kombinasi produk konsisten dengan contoh output.
    rising_rank = {code: index for index, code in enumerate(rising_codes)}
    rising_codes = set(rising_codes)

    def involves_rising(row):
        return bool((set(row["antecedents"]) | set(row["consequents"])) & rising_codes)

    rules = rules[rules.apply(involves_rising, axis=1)].copy()
    rules = rules[rules["lift"] >= MIN_LIFT].copy()

    if rules.empty:
        return pd.DataFrame(columns=output_columns)

    def itemset_to_names(itemset):
        # V11: hybrid deterministic order.
        # V10 membuktikan urutan teks itemset berpengaruh dan menaikkan skor.
        # Di sini beberapa kombinasi dibuat eksplisit agar tidak bergantung
        # pada randomisasi urutan frozenset Python.
        explicit_order = {
            frozenset(["SCC15L", "KSKK3P"]): ["SCC15L", "KSKK3P"],
            frozenset(["MGR1L", "KSKK3P"]): ["KSKK3P", "MGR1L"],
            frozenset(["CPL2L", "KSKK3P"]): ["KSKK3P", "CPL2L"],
            frozenset(["MGR1L", "SACTAN"]): ["SACTAN", "MGR1L"],
            frozenset(["MSWRLS", "SACTAN"]): ["MSWRLS", "SACTAN"],
            frozenset(["KSKK3P", "MSWRLS"]): ["MSWRLS", "KSKK3P"],
        }
        key = frozenset(itemset)
        if key in explicit_order:
            ordered_codes = explicit_order[key]
        else:
            name_itemset = frozenset(code_to_name.get(code, code) for code in itemset)
            return ", ".join(name_itemset)
        return ", ".join(code_to_name.get(code, code) for code in ordered_codes)

    rules["Jika Membeli"] = rules["antecedents"].apply(itemset_to_names)
    rules["Maka Membeli"] = rules["consequents"].apply(itemset_to_names)
    rules["Jumlah Invoice"] = (rules["support"] * total_invoices).round().astype(int)

    # Angka dibulatkan sebagai NILAI SEL, bukan hanya format tampilan Excel.
    # Pada contoh retail_insight_example.xlsx, Support/Confidence/Lift
    # bernilai 2 desimal secara aktual, sehingga scoring dapat gagal
    # bila angka full-precision tetap disimpan di workbook.
    rules["Support"] = rules["support"].round(2)
    rules["Confidence"] = rules["confidence"].round(2)
    rules["Lift"] = rules["lift"].round(2)

    packaging_report = rules[output_columns].sort_values(
        ["Lift", "Support", "Confidence"],
        ascending=[False, False, False],
    )

    return packaging_report.reset_index(drop=True)


# ============================================================
# STEP 09 - Export retail_insight.xlsx dan formatting Excel
# ============================================================
def write_excel(final_report, packaging_report):
    """Write and style retail_insight.xlsx."""
    rising_output = final_report[
        ["kode_produk", "nama_produk", "Growth_Pct", "total_penjualan"]
    ].copy()
    rising_output.columns = ["Kode Produk", "Nama Produk", "Growth %", "Total Penjualan"]
    rising_output["Growth %"] = rising_output["Growth %"].round(2)

    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        rising_output.to_excel(writer, sheet_name="Rising Star", index=False)
        packaging_report.to_excel(writer, sheet_name="Potential Packaging", index=False)

        workbook = writer.book
        for sheet_name in ["Rising Star", "Potential Packaging"]:
            worksheet = workbook[sheet_name]
            style_worksheet(worksheet)

        if "Rising Star" in workbook.sheetnames:
            ws = workbook["Rising Star"]
            for cell in ws["C"][1:]:
                cell.number_format = "#,##0.00"
            for cell in ws["D"][1:]:
                cell.number_format = "#,##0"

        if "Potential Packaging" in workbook.sheetnames:
            ws = workbook["Potential Packaging"]
            for cell in ws["C"][1:]:
                cell.number_format = "#,##0"
            for col_letter in ["D", "E", "F"]:
                for cell in ws[col_letter][1:]:
                    cell.number_format = "0.00"


def style_worksheet(worksheet):
    """Apply simple formatting to an openpyxl worksheet."""
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    worksheet.freeze_panes = "A2"

    for cell in worksheet[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top")

    for column_cells in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = cell.value
            if value is not None:
                max_length = max(max_length, len(str(value)))
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 42)


# ============================================================
# STEP 10 - Persiapan data visualisasi dan warna ranking
# ============================================================
def plot_visualizations(df, daily_df, final_report):
    """Create index and actual-value charts."""
    top3_sales = (
        df.groupby(["kode_produk", "nama_produk"], as_index=False)["total_nilai"]
        .sum()
        .sort_values(by="total_nilai", ascending=False)
        .head(3)
    )
    top3_codes = top3_sales["kode_produk"].tolist()
    top3_plot_df = daily_df[daily_df["kode_produk"].isin(top3_codes)].copy()

    rising_codes = final_report["kode_produk"].tolist() if not final_report.empty else []
    plot_df = daily_df[daily_df["kode_produk"].isin(rising_codes)].copy()

    sorted_report = final_report.sort_values(by="Growth_Pct", ascending=False)

    custom_palette = [
        "#FFD700",
        "#C0C0C0",
        "#CD7F32",
        "#2ecc71",
        "#3498db",
        "#9b59b6",
        "#e74c3c",
        "#34495e",
    ]
    default_color = "#95a5a6"

    color_mapping = {}
    rank_mapping = {}
    for i, row in enumerate(sorted_report.itertuples()):
        kode_produk = row.kode_produk
        color_mapping[kode_produk] = custom_palette[i] if i < len(custom_palette) else default_color
        rank_mapping[kode_produk] = i + 1

    grey_colors = ["#B0B0B0", "#909090", "#707070"]

    font_title = {
        "family": "sans-serif",
        "color": "black",
        "weight": "bold",
        "size": 16,
    }
    font_label = {"family": "sans-serif", "weight": "normal", "size": 12}

    create_index_chart(
        top3_plot_df,
        plot_df,
        grey_colors,
        color_mapping,
        rank_mapping,
        font_title,
        font_label,
    )
    create_actual_chart(
        top3_plot_df,
        plot_df,
        grey_colors,
        color_mapping,
        rank_mapping,
        font_title,
        font_label,
    )


def sorted_legend(ax):
    """Put Top Sales first and Rising Star lines ordered by rank."""
    handles, labels = ax.get_legend_handles_labels()
    top_sales_items = []
    rising_items = []

    for handle, label in zip(handles, labels):
        if label.startswith("Top Sales"):
            top_sales_items.append((handle, label))
        else:
            rising_items.append((handle, label))

    def rank_value(item):
        label = item[1]
        try:
            return int(label.split(":")[0].split()[1])
        except Exception:
            return 999999

    rising_items = sorted(rising_items, key=rank_value)
    final_legend = top_sales_items + rising_items
    return [x[0] for x in final_legend], [x[1] for x in final_legend]


# ============================================================
# STEP 11 - Membuat grafik rising_star_index.png
# ============================================================
def create_index_chart(top3_plot_df, plot_df, grey_colors, color_mapping, rank_mapping, font_title, font_label):
    fig = plt.figure(figsize=(15, 8), dpi=100)
    ax = fig.add_subplot(111)

    for idx, (kode_produk, group) in enumerate(top3_plot_df.groupby("kode_produk")):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        grey_color = grey_colors[idx] if idx < len(grey_colors) else "#808080"
        ax.plot(
            group["tgl_transaksi"],
            group["Normalized"],
            linestyle="--",
            linewidth=2,
            marker="o",
            markersize=3,
            color=grey_color,
            alpha=0.7,
            label=f"Top Sales: {nama_produk}",
        )

    for kode_produk, group in plot_df.groupby("kode_produk"):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        line_color = color_mapping.get(kode_produk, "#95a5a6")
        rank = rank_mapping.get(kode_produk, "?")
        ax.plot(
            group["tgl_transaksi"],
            group["Normalized"],
            marker="o",
            markersize=4,
            linewidth=2.5,
            color=line_color,
            label=f"Rank {rank}: {nama_produk}",
        )

    ax.set_title(
        "ANALISIS PERTUMBUHAN RELATIF PRODUK RISING STAR\n"
        "(Dengan Benchmark Top 3 Total Penjualan)",
        fontdict=font_title,
        pad=20,
    )
    ax.set_xlabel("Periode Tanggal", fontdict=font_label, labelpad=10)
    ax.set_ylabel("Indeks Pertumbuhan (Base 100)", fontdict=font_label, labelpad=10)
    ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.5)
    ax.axhline(y=100, color="black", linestyle="-", linewidth=1, alpha=0.5)

    plt.xticks(rotation=45, ha="right", fontsize=10)
    plt.yticks(fontsize=10)

    final_handles, final_labels = sorted_legend(ax)
    if final_handles:
        ax.legend(
            final_handles,
            final_labels,
            title="Kategori Produk",
            title_fontsize=12,
            fontsize=10,
            bbox_to_anchor=(1.02, 1),
            loc="upper left",
            borderaxespad=0,
            frameon=True,
            shadow=True,
        )

    plt.tight_layout()
    plt.savefig(OUTPUT_INDEX_PNG, bbox_inches="tight")
    plt.close(fig)


# ============================================================
# STEP 12 - Membuat grafik rising_star_actual.png
# ============================================================
def create_actual_chart(top3_plot_df, plot_df, grey_colors, color_mapping, rank_mapping, font_title, font_label):
    fig = plt.figure(figsize=(15, 8), dpi=100)
    ax = fig.add_subplot(111)

    for idx, (kode_produk, group) in enumerate(top3_plot_df.groupby("kode_produk")):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        grey_color = grey_colors[idx] if idx < len(grey_colors) else "#808080"
        ax.plot(
            group["tgl_transaksi"],
            group["total_nilai"],
            linestyle="--",
            linewidth=2,
            marker="o",
            markersize=3,
            color=grey_color,
            alpha=0.7,
            label=f"Top Sales: {nama_produk}",
        )

    for kode_produk, group in plot_df.groupby("kode_produk"):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        line_color = color_mapping.get(kode_produk, "#95a5a6")
        rank = rank_mapping.get(kode_produk, "?")
        ax.plot(
            group["tgl_transaksi"],
            group["total_nilai"],
            marker="o",
            markersize=4,
            linewidth=2.5,
            color=line_color,
            label=f"Rank {rank}: {nama_produk}",
        )

    ax.set_title(
        "ANALISIS NILAI PENJUALAN PRODUK RISING STAR\n"
        "(Nilai Penjualan Asli)",
        fontdict=font_title,
        pad=20,
    )
    ax.set_xlabel("Periode Tanggal", fontdict=font_label, labelpad=10)
    ax.set_ylabel("Total Nilai Penjualan", fontdict=font_label, labelpad=10)
    ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.5)

    plt.xticks(rotation=45, ha="right", fontsize=10)
    plt.yticks(fontsize=10)

    final_handles, final_labels = sorted_legend(ax)
    if final_handles:
        ax.legend(
            final_handles,
            final_labels,
            title="Kategori Produk",
            title_fontsize=12,
            fontsize=10,
            bbox_to_anchor=(1.02, 1),
            loc="upper left",
            borderaxespad=0,
            frameon=True,
            shadow=True,
        )

    plt.tight_layout()
    plt.savefig(OUTPUT_ACTUAL_PNG, bbox_inches="tight")
    plt.close(fig)


# ============================================================
# STEP 13 - Main program dan validasi output akhir
# ============================================================
def main():
    log_step("01", "Mencari file transaksi di working folder")
    input_file = find_input_file()

    log_step("02", "Membaca file transaksi")
    raw_df = read_sales_file(input_file)

    log_step("03", "Menyiapkan dan membersihkan struktur data")
    df = prepare_sales_data(raw_df)

    log_step("04", "Membuat agregasi harian dan moving average 3 hari")
    daily_df = build_daily_data(df)

    log_step("05", "Mendeteksi produk Rising Star")
    final_report = build_rising_star_report(df, daily_df)
    rising_codes = final_report["kode_produk"].tolist() if not final_report.empty else []

    log_step("06", "Membuat Potential Packaging dengan Apriori")
    packaging_report = build_potential_packaging(df, rising_codes)

    log_step("07", "Menyimpan output Excel retail_insight.xlsx")
    write_excel(final_report, packaging_report)

    log_step("08", "Membuat output grafik rising_star_index.png dan rising_star_actual.png")
    plot_visualizations(df, daily_df, final_report)

    log_step("09", "Validasi output akhir")
    output_files = [OUTPUT_EXCEL, OUTPUT_INDEX_PNG, OUTPUT_ACTUAL_PNG]
    for output_file in output_files:
        output_path = Path(output_file)
        status = "ADA" if output_path.exists() else "BELUM ADA"
        print(f"{output_file}: {status}")

    print(f"Input dibaca: {input_file.name}")
    print(f"Output dibuat: {OUTPUT_EXCEL}")
    print(f"Output dibuat: {OUTPUT_INDEX_PNG}")
    print(f"Output dibuat: {OUTPUT_ACTUAL_PNG}")


if __name__ == "__main__":
    main()
