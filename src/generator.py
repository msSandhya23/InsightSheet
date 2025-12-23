"""Excel Report Generator
- Load CSV with pandas
- Create pivot tables
- Generate charts with matplotlib
- Export styled Excel using openpyxl
"""

import os
from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font
from openpyxl.drawing.image import Image


def load_csv(path: str) -> pd.DataFrame:
    df = pd.read_csv(path, parse_dates=True)
    # derive Revenue
    if "Revenue" not in df.columns and "Units" in df.columns and "Price" in df.columns:
        df["Revenue"] = df["Units"] * df["Price"]
    return df


def create_pivot(
    df: pd.DataFrame, index=["Region"], columns="Product", values="Revenue"
) -> pd.DataFrame:
    
    try:
        pivot = pd.pivot_table(
            df, index=index, columns=columns, values=values, aggfunc="sum", fill_value=0
        )
        return pivot
    except Exception:
        
        cats = df.select_dtypes(include=["object", "category"]).columns.tolist()
        nums = df.select_dtypes(include="number").columns.tolist()
        if cats:
            idx = [cats[0]]
            col = cats[1] if len(cats) > 1 else None
            if nums:
                val = nums[0]
                if col:
                    pivot = pd.pivot_table(
                        df,
                        index=idx,
                        columns=col,
                        values=val,
                        aggfunc="sum",
                        fill_value=0,
                    )
                else:
                    pivot = df.groupby(idx)[val].sum().to_frame()
            else:
                
                if col:
                    pivot = pd.pivot_table(
                        df,
                        index=idx,
                        columns=col,
                        values=idx[0],
                        aggfunc="count",
                        fill_value=0,
                    )
                else:
                    pivot = df.groupby(idx).size().to_frame(name="Count")
            return pivot
        else:
            
            nums_df = df.select_dtypes(include="number")
            return nums_df.describe().T


def summary_stats(df: pd.DataFrame) -> pd.DataFrame:
    
    num = df.select_dtypes(include="number").describe()
    
    top_cat = {}
    try:
        for c in df.select_dtypes(include=["object", "category"]).columns:
            top = df[c].value_counts().head(3)
            top_cat[c] = "; ".join([f"{v} ({n})" for v, n in top.items()])
    except Exception:
        top_cat = {}
    top_cat_df = pd.DataFrame.from_dict(
        top_cat, orient="index", columns=["Top 3 (value (count))"]
    ).T
    
    return {"numeric": num, "top_cat": top_cat_df}


def create_chart(pivot_df: pd.DataFrame, out_path: str) -> str:
    plt.style.use("seaborn-v0_8")
    fig, ax = plt.subplots(figsize=(8, 4))
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    try:
        if getattr(pivot_df, "empty", False) or pivot_df.size == 0:
            
            ax.text(0.5, 0.5, "No data to plot", ha="center", va="center")
        else:
            
            if pivot_df.ndim == 1 or pivot_df.shape[1] == 1:
                series = pivot_df.iloc[:, 0] if pivot_df.ndim > 1 else pivot_df
                series.plot(kind="bar", ax=ax)
                ax.set_ylabel(series.name or "Value")
            else:
                totals = pivot_df.sum(axis=1)
                totals.plot(kind="bar", ax=ax)
                ax.set_ylabel("Total")
            ax.set_title("Chart")
            ax.set_xlabel("")
        plt.tight_layout()
        fig.savefig(out_path)
    except Exception:
        
        ax.clear()
        ax.text(0.5, 0.5, "No data to plot", ha="center", va="center")
        plt.tight_layout()
        fig.savefig(out_path)
    finally:
        plt.close(fig)
    return out_path


def export_to_excel(
    input_df: pd.DataFrame,
    pivot_df: pd.DataFrame,
    summary_obj,
    chart_path: str,
    out_path: str,
):
    wb = Workbook()
    
    ws = wb.active
    ws.title = "Pivot"

    
    try:
        for r in dataframe_to_rows(pivot_df.reset_index(), index=False, header=True):
            ws.append(r)
        for cell in ws[1]:
            cell.font = Font(bold=True)
    except Exception:
        ws.append(["No pivot available for this dataset."])

    
    if chart_path and Path(chart_path).exists():
        try:
            img = Image(chart_path)
            ws.add_image(img, "G2")
        except Exception:
            pass

    
    ws2 = wb.create_sheet("Summary")
    ws2.title = "Summary"
    
    if isinstance(summary_obj, dict):
        num = summary_obj.get("numeric")
        top_cat = summary_obj.get("top_cat")
        if isinstance(num, pd.DataFrame):
            ws2.append(["Numeric summary"])
            for r in dataframe_to_rows(num.reset_index(), index=False, header=True):
                ws2.append(r)
        if isinstance(top_cat, pd.DataFrame):
            ws2.append([])
            ws2.append(["Top categorical values (column: value (count))"])
            for r in dataframe_to_rows(top_cat.reset_index(), index=False, header=True):
                ws2.append(r)
    else:
        
        try:
            for r in dataframe_to_rows(
                summary_obj.reset_index(), index=False, header=True
            ):
                ws2.append(r)
        except Exception:
            ws2.append(["No summary available."])

    
    ws3 = wb.create_sheet("Data")
    ws3.title = "Data"
    for r in dataframe_to_rows(
        input_df.reset_index(drop=True), index=False, header=True
    ):
        ws3.append(r)

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out_path)
    except Exception as e:
        raise RuntimeError(f"Failed to save Excel file to {out_path}: {e}")

    if not Path(out_path).exists():
        raise RuntimeError(f"Excel file was not found after save at {out_path}")

    return str(Path(out_path).resolve())


def run(input_csv: str, output_excel: str, chart_path: str = None):
    print(f"Loading {input_csv}...")
    df = load_csv(input_csv)
    pivot = create_pivot(df)
    summary = summary_stats(df)

    if chart_path is None:
        chart_path = Path(output_excel).with_suffix(".png")
    
    try:
        chart_path = create_chart(pivot, str(chart_path))
    except Exception:
        chart_path = str(Path(output_excel).with_suffix(".png"))

    print(f"Exporting to {output_excel}...")
    saved = export_to_excel(df, pivot, summary, chart_path, output_excel)
    
    if not Path(saved).exists():
        raise RuntimeError(f"Export failed, output file not found at {saved}")
    print(f"Done. Saved to {saved}")
    return str(Path(saved).resolve())


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Excel Report Generator")
    parser.add_argument("-i", "--input", required=True, help="Input CSV file")
    parser.add_argument(
        "-o", "--output", required=True, help="Output Excel file (.xlsx)"
    )
    args = parser.parse_args()
    run(args.input, args.output)
