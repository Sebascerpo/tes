from pathlib import Path

import pandas as pd

from generar_por_asesor import add_duplicate_analysis, safe_sheet_name


DAY_MAP = {
    "LU": "Lunes",
    "MA": "Martes",
    "MI": "Miercoles",
    "JU": "Jueves",
    "VI": "Viernes",
    "SA": "Sabado",
    "DO": "Domingo",
}

DAY_ORDER = ["LU", "MA", "MI", "JU", "VI", "SA", "DO"]


def clean_text(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def parse_visit_days(value: object) -> list[str]:
    raw = clean_text(value).upper()
    if not raw:
        return []

    normalized = "".join(char for char in raw if char.isalpha())
    days: list[str] = []

    for index in range(0, len(normalized), 2):
        token = normalized[index:index + 2]
        if token in DAY_MAP and token not in days:
            days.append(token)

    return [day for day in DAY_ORDER if day in days]


def build_day_counts(df: pd.DataFrame) -> dict[str, int]:
    counts = {DAY_MAP[day]: 0 for day in DAY_ORDER}

    for days in df["Dias de visita"].apply(parse_visit_days):
        for day in days:
            counts[DAY_MAP[day]] += 1

    return counts


def extract_removed_duplicates(analyzed_df: pd.DataFrame) -> pd.DataFrame:
    duplicate_groups = analyzed_df[
        analyzed_df["Direccion_Base"].ne("") & analyzed_df["Duplicado_Direccion"].eq("SI")
    ]

    removed_frames: list[pd.DataFrame] = []

    for _, group in duplicate_groups.groupby("Direccion_Base", sort=False):
        if len(group) <= 1:
            continue

        kept_row = group.iloc[0]
        removed = group.iloc[1:].copy()
        removed["Cod Cliente Conservado"] = clean_text(kept_row.get("Cod Cliente", ""))
        removed["Nombre Cliente Conservado"] = clean_text(kept_row.get("Nombre Cliente", ""))
        removed["Direccion Conservada"] = clean_text(kept_row.get("Direccion", ""))
        removed["Dias de visita Conservado"] = clean_text(kept_row.get("Dias de visita", ""))
        removed_frames.append(removed)

    if not removed_frames:
        return analyzed_df.iloc[0:0].copy()

    removed_df = pd.concat(removed_frames).sort_index()
    return removed_df


def deduplicate_vendor_sheet(analyzed_df: pd.DataFrame) -> pd.DataFrame:
    removed_duplicates = extract_removed_duplicates(analyzed_df)
    if removed_duplicates.empty:
        return analyzed_df.copy().reset_index(drop=True)

    removed_indices = set(removed_duplicates.index)
    result = analyzed_df.drop(index=removed_indices).copy()
    return result.reset_index(drop=True)


def build_summary_row(
    asesor: object,
    analyzed_df: pd.DataFrame,
    deduplicated_df: pd.DataFrame,
    removed_duplicates_df: pd.DataFrame,
) -> dict[str, object]:
    total_clientes_inicial = len(analyzed_df)
    total_clientes_duplicados = len(removed_duplicates_df)
    total_clientes_final = len(deduplicated_df)
    porcentaje_duplicados = (
        total_clientes_duplicados / total_clientes_inicial
        if total_clientes_inicial
        else 0
    )

    summary_row = {
        "Cod.Asesor": asesor,
        "Total_Clientes_Inicial": total_clientes_inicial,
        "Total_Clientes_Duplicados": total_clientes_duplicados,
        "Total_Clientes_Final": total_clientes_final,
        "Porcentaje_Duplicados": porcentaje_duplicados,
    }
    summary_row.update(build_day_counts(deduplicated_df))
    return summary_row


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    input_file = base_dir / "base-de-datos-nkm.xlsx"
    output_file = base_dir / "clientes_por_asesor_depurado.xlsx"

    df = pd.read_excel(input_file)

    advisor_column = "Cod.Asesor"
    address_column = "Direccion"

    if advisor_column not in df.columns:
        raise ValueError(f"No existe la columna '{advisor_column}' en el archivo.")
    if address_column not in df.columns:
        raise ValueError(f"No existe la columna '{address_column}' en el archivo.")

    summary_rows: list[dict[str, object]] = []
    vendor_sheets: list[tuple[str, pd.DataFrame]] = []
    removed_duplicates_all: list[pd.DataFrame] = []

    for asesor, subdf in df.groupby(advisor_column, dropna=False):
        analyzed_df = add_duplicate_analysis(subdf)
        removed_duplicates_df = extract_removed_duplicates(analyzed_df)
        deduplicated_df = deduplicate_vendor_sheet(analyzed_df)

        if not removed_duplicates_df.empty:
            removed_duplicates_all.append(removed_duplicates_df)

        summary_rows.append(
            build_summary_row(
                asesor,
                analyzed_df,
                deduplicated_df,
                removed_duplicates_df,
            )
        )
        vendor_sheets.append((safe_sheet_name(asesor), deduplicated_df))

    summary_df = pd.DataFrame(summary_rows)
    summary_df["_sort_cod_asesor"] = summary_df["Cod.Asesor"].apply(
        lambda value: "" if pd.isna(value) else str(value)
    )
    summary_df = summary_df.sort_values(by="_sort_cod_asesor", na_position="last").drop(
        columns="_sort_cod_asesor"
    )
    summary_df["Porcentaje_Duplicados"] = summary_df["Porcentaje_Duplicados"].fillna(0)

    duplicates_sheet_df = (
        pd.concat(removed_duplicates_all, ignore_index=True)
        if removed_duplicates_all
        else pd.DataFrame()
    )

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        duplicates_sheet_df.to_excel(writer, sheet_name="Clientes Duplicados", index=False)
        duplicates_sheet = writer.sheets["Clientes Duplicados"]
        duplicates_sheet.freeze_panes = "A2"
        duplicates_sheet.auto_filter.ref = duplicates_sheet.dimensions

        summary_df.to_excel(writer, sheet_name="Resumen", index=False)
        summary_sheet = writer.sheets["Resumen"]
        summary_sheet.freeze_panes = "A2"
        summary_sheet.auto_filter.ref = summary_sheet.dimensions

        porcentaje_col = summary_df.columns.get_loc("Porcentaje_Duplicados") + 1
        for row in range(2, len(summary_df) + 2):
            summary_sheet.cell(row=row, column=porcentaje_col).number_format = "0.00%"

        for sheet_name, vendor_df in vendor_sheets:
            vendor_df.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

    print(f"Archivo generado: {output_file}")


if __name__ == "__main__":
    main()
