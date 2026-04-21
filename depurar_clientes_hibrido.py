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
TMD_PREFIX = "TMD"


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


def normalize_client_code(series: pd.Series) -> pd.Series:
    return series.apply(clean_text)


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
        removed["Motivo_Eliminacion"] = "Duplicado por direccion TMD"
        removed["Cod Cliente Conservado"] = clean_text(kept_row.get("Cod Cliente", ""))
        removed["Nombre Cliente Conservado"] = clean_text(kept_row.get("Nombre Cliente", ""))
        removed["Direccion Conservada"] = clean_text(kept_row.get("Direccion", ""))
        removed["Dias de visita Conservado"] = clean_text(kept_row.get("Dias de visita", ""))
        removed_frames.append(removed)

    if not removed_frames:
        return analyzed_df.iloc[0:0].copy()

    return pd.concat(removed_frames).sort_index()


def deduplicate_tmd_sheet(subdf: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    analyzed_df = add_duplicate_analysis(subdf)
    removed_duplicates = extract_removed_duplicates(analyzed_df)
    if removed_duplicates.empty:
        return analyzed_df.reset_index(drop=True), removed_duplicates

    final_df = analyzed_df.drop(index=removed_duplicates.index).copy().reset_index(drop=True)
    return final_df, removed_duplicates


def build_summary_row(
    asesor_code: object,
    asesor_name: object,
    original_df: pd.DataFrame,
    final_df: pd.DataFrame,
    removed_from_listado: pd.DataFrame,
    removed_from_tmd: pd.DataFrame,
) -> dict[str, object]:
    initial_count = len(original_df)
    removed_listado_count = len(removed_from_listado)
    removed_tmd_count = len(removed_from_tmd)
    total_removed = removed_listado_count + removed_tmd_count
    final_count = len(final_df)

    row = {
        "Cod.Asesor": asesor_code,
        "Asesor": clean_text(asesor_name),
        "Total_Clientes_Inicial": initial_count,
        "Eliminados_Por_Listado": removed_listado_count,
        "Eliminados_Por_Direccion_TMD": removed_tmd_count,
        "Total_Clientes_Eliminados": total_removed,
        "Total_Clientes_Final": final_count,
    }
    row.update(build_day_counts(final_df))
    return row


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    base_file = base_dir / "base-de-datos-nkm.xlsx"
    listado_file = base_dir / "LISTADO DE CLIENTES A INACTIVAR NKM DUPLICADOS.xlsx"
    output_file = base_dir / "clientes_por_asesor_depurado_hibrido.xlsx"

    base_df = pd.read_excel(base_file)
    listado_df = pd.read_excel(listado_file, sheet_name="listado")

    advisor_column = "Cod.Asesor"
    advisor_name_column = "Asesor"
    client_column = "Cod Cliente"

    for column in [advisor_column, advisor_name_column, client_column, "Dias de visita"]:
        if column not in base_df.columns:
            raise ValueError(f"No existe la columna '{column}' en la base principal.")
    if client_column not in listado_df.columns:
        raise ValueError(f"No existe la columna '{client_column}' en el listado de inactivacion.")

    base_df[client_column] = normalize_client_code(base_df[client_column])
    listado_df[client_column] = normalize_client_code(listado_df[client_column])

    listado_codes = set(listado_df[client_column])
    base_codes = set(base_df[client_column])

    unmatched_codes_df = listado_df[~listado_df[client_column].isin(base_codes)].copy()

    summary_rows: list[dict[str, object]] = []
    vendor_sheets: list[tuple[str, pd.DataFrame]] = []
    removed_rows_all: list[pd.DataFrame] = []

    for asesor_code, subdf in base_df.groupby(advisor_column, dropna=False):
        asesor_code_str = clean_text(asesor_code)
        asesor_name = subdf[advisor_name_column].iloc[0] if advisor_name_column in subdf.columns else ""

        is_tmd = asesor_code_str.upper().startswith(TMD_PREFIX)

        removed_from_listado = subdf.iloc[0:0].copy()
        removed_from_tmd = subdf.iloc[0:0].copy()

        if is_tmd:
            final_df, removed_from_tmd = deduplicate_tmd_sheet(subdf)
        else:
            removal_mask = subdf[client_column].isin(listado_codes)
            removed_from_listado = subdf[removal_mask].copy()
            if not removed_from_listado.empty:
                removed_from_listado["Motivo_Eliminacion"] = "Listado inactivar no TMD"
            final_df = subdf[~removal_mask].copy().reset_index(drop=True)

        if not removed_from_listado.empty:
            removed_rows_all.append(removed_from_listado)
        if not removed_from_tmd.empty:
            removed_rows_all.append(removed_from_tmd)

        summary_rows.append(
            build_summary_row(
                asesor_code,
                asesor_name,
                subdf,
                final_df,
                removed_from_listado,
                removed_from_tmd,
            )
        )
        vendor_sheets.append((safe_sheet_name(asesor_code), final_df))

    summary_df = pd.DataFrame(summary_rows)
    summary_df["_sort_cod_asesor"] = summary_df["Cod.Asesor"].apply(clean_text)
    summary_df = summary_df.sort_values(by="_sort_cod_asesor", na_position="last").drop(
        columns="_sort_cod_asesor"
    )

    removed_df = (
        pd.concat(removed_rows_all, ignore_index=True)
        if removed_rows_all
        else pd.DataFrame(columns=base_df.columns.tolist() + ["Motivo_Eliminacion"])
    )
    if not unmatched_codes_df.empty:
        unmatched_codes_df["Motivo_Observacion"] = "Cod Cliente no encontrado en base principal"

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        removed_df.to_excel(writer, sheet_name="Clientes Eliminados", index=False)
        removed_sheet = writer.sheets["Clientes Eliminados"]
        removed_sheet.freeze_panes = "A2"
        removed_sheet.auto_filter.ref = removed_sheet.dimensions

        summary_df.to_excel(writer, sheet_name="Resumen", index=False)
        summary_sheet = writer.sheets["Resumen"]
        summary_sheet.freeze_panes = "A2"
        summary_sheet.auto_filter.ref = summary_sheet.dimensions

        if not unmatched_codes_df.empty:
            unmatched_codes_df.to_excel(writer, sheet_name="No Encontrados", index=False)
            unmatched_sheet = writer.sheets["No Encontrados"]
            unmatched_sheet.freeze_panes = "A2"
            unmatched_sheet.auto_filter.ref = unmatched_sheet.dimensions

        for sheet_name, vendor_df in vendor_sheets:
            vendor_df.to_excel(writer, sheet_name=sheet_name, index=False)
            vendor_sheet = writer.sheets[sheet_name]
            vendor_sheet.freeze_panes = "A2"
            vendor_sheet.auto_filter.ref = vendor_sheet.dimensions

    print(f"Archivo generado: {output_file}")
    print(f"Clientes eliminados: {len(removed_df)}")
    print(f"Codigos del listado no encontrados en base: {len(unmatched_codes_df)}")


if __name__ == "__main__":
    main()
