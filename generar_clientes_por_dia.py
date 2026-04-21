from __future__ import annotations

from pathlib import Path

import pandas as pd

from depurar_clientes_hibrido import TMD_PREFIX, deduplicate_tmd_sheet, normalize_client_code
from generar_por_asesor import add_duplicate_analysis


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

    normalized = "".join(ch for ch in raw if ch.isalpha())
    days: list[str] = []
    for idx in range(0, len(normalized), 2):
        token = normalized[idx : idx + 2]
        if token in DAY_MAP and token not in days:
            days.append(token)
    return [day for day in DAY_ORDER if day in days]


def write_by_day_excel(df: pd.DataFrame, output_file: Path) -> None:
    if "Dias de visita" not in df.columns:
        raise ValueError("No existe la columna 'Dias de visita' en la base.")

    days_series = df["Dias de visita"].apply(parse_visit_days)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        for day in DAY_ORDER:
            sheet_name = DAY_MAP[day]
            mask = days_series.apply(lambda days, current=day: current in days)
            day_df = df.loc[mask].copy()
            day_df.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

        # Clientes sin día asignado
        sin_dia_mask = days_series.apply(lambda days: len(days) == 0)
        sin_dia_df = df.loc[sin_dia_mask].copy()
        if not sin_dia_df.empty:
            sheet_name = "Sin definir"
            sin_dia_df.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions


def only_tmd(df: pd.DataFrame) -> pd.DataFrame:
    if "Cod.Asesor" not in df.columns:
        raise ValueError("No existe la columna 'Cod.Asesor' en la base.")
    mask = df["Cod.Asesor"].apply(lambda value: str(value).strip().upper().startswith(TMD_PREFIX))
    return df.loc[mask].copy().reset_index(drop=True)


def build_depurado_hibrido(base_df: pd.DataFrame, listado_df: pd.DataFrame) -> pd.DataFrame:
    advisor_column = "Cod.Asesor"
    client_column = "Cod Cliente"

    for col in [advisor_column, client_column]:
        if col not in base_df.columns:
            raise ValueError(f"No existe la columna '{col}' en la base principal.")
    if client_column not in listado_df.columns:
        raise ValueError(f"No existe la columna '{client_column}' en el listado de inactivacion.")

    base_df = base_df.copy()
    listado_df = listado_df.copy()

    base_df[client_column] = normalize_client_code(base_df[client_column])
    listado_df[client_column] = normalize_client_code(listado_df[client_column])
    listado_codes = set(listado_df[client_column])

    final_frames: list[pd.DataFrame] = []

    for asesor_code, subdf in base_df.groupby(advisor_column, dropna=False):
        asesor_code_str = str(asesor_code).strip()
        is_tmd = asesor_code_str.upper().startswith(TMD_PREFIX)

        if is_tmd:
            final_df, _removed = deduplicate_tmd_sheet(subdf)
        else:
            removal_mask = subdf[client_column].isin(listado_codes)
            final_df = subdf.loc[~removal_mask].copy().reset_index(drop=True)

        final_frames.append(final_df)

    if not final_frames:
        return base_df.iloc[0:0].copy()

    return pd.concat(final_frames, ignore_index=True)


def remove_all_duplicates_tmd(df: pd.DataFrame) -> pd.DataFrame:
    """
    Para TMD, si existe un duplicado (por direccion base o por codigo),
    se eliminan TODOS los registros involucrados.
    """

    result = df.copy()

    if "Cod Cliente" in result.columns:
        result["Cod Cliente"] = normalize_client_code(result["Cod Cliente"])
        duplicated_codes = result["Cod Cliente"].duplicated(keep=False) & result["Cod Cliente"].ne("")
        result = result.loc[~duplicated_codes].copy()

    analyzed = add_duplicate_analysis(result)
    if "Direccion_Base" in analyzed.columns:
        dup_address_mask = analyzed["Direccion_Base"].ne("") & analyzed["Direccion_Base"].duplicated(keep=False)
        analyzed = analyzed.loc[~dup_address_mask].copy()

    return analyzed[df.columns].reset_index(drop=True)


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    input_file = base_dir / "base-de-datos-nkm.xlsx"
    listado_file = base_dir / "LISTADO DE CLIENTES A INACTIVAR NKM DUPLICADOS.xlsx"

    output_full = base_dir / "clientes_por_dia_tmd_base_completa.xlsx"
    output_depurado = base_dir / "clientes_por_dia_tmd_base_depurada.xlsx"
    output_sin_duplicados = base_dir / "clientes_por_dia_tmd_base_sin_duplicados.xlsx"

    base_df = pd.read_excel(input_file)
    listado_df = pd.read_excel(listado_file, sheet_name="listado")

    # 1) Base completa (sin filtrar), pero SOLO TMD
    tmd_full = only_tmd(base_df)
    write_by_day_excel(tmd_full, output_full)

    # 2) Base depurada usando la misma logica de depurar_clientes_hibrido.py y luego SOLO TMD
    depurado = build_depurado_hibrido(base_df, listado_df)
    tmd_depurado = only_tmd(depurado)
    write_by_day_excel(tmd_depurado, output_depurado)

    # 3) Base depurada (mismos metodos) + SOLO TMD, pero eliminando TODOS los duplicados
    tmd_sin_duplicados = remove_all_duplicates_tmd(tmd_depurado)
    write_by_day_excel(tmd_sin_duplicados, output_sin_duplicados)

    print(f"Archivo generado (TMD base completa): {output_full}")
    print(f"Archivo generado (TMD base depurada): {output_depurado}")
    print(f"Archivo generado (TMD sin duplicados): {output_sin_duplicados}")


if __name__ == "__main__":
    main()

