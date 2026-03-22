from pathlib import Path

import pandas as pd

from generar_por_asesor import add_duplicate_analysis, safe_sheet_name


def build_summary_row(asesor: object, analyzed_df: pd.DataFrame) -> dict[str, object]:
    total_clientes_inicial = len(analyzed_df)
    mask_duplicados = analyzed_df["Duplicado_Direccion"] == "SI"

    # Cuenta solo los duplicados reales: si un grupo tiene 3 filas, cuenta 2.
    total_clientes_duplicados = 0
    for _, group in analyzed_df.loc[mask_duplicados].groupby("Direccion_Base"):
        total_clientes_duplicados += max(len(group) - 1, 0)

    porcentaje_duplicados = (
        total_clientes_duplicados / total_clientes_inicial
        if total_clientes_inicial
        else 0
    )
    total_clientes_final = total_clientes_inicial - total_clientes_duplicados

    return {
        "Cod.Asesor": asesor,
        "Total_Clientes_Inicial": total_clientes_inicial,
        "Total_Clientes_Duplicados": total_clientes_duplicados,
        "Total_Clientes_Final": total_clientes_final,
        "Porcentaje_Duplicados": porcentaje_duplicados,
    }


def deduplicate_vendor_sheet(analyzed_df: pd.DataFrame) -> pd.DataFrame:
    sin_direccion_base = analyzed_df["Direccion_Base"].eq("")
    unicos = analyzed_df[sin_direccion_base].copy()
    deduplicados = analyzed_df[~sin_direccion_base].drop_duplicates(subset=["Direccion_Base"], keep="first")

    result = pd.concat([deduplicados, unicos], ignore_index=False)
    result = result.sort_index().reset_index(drop=True)
    return result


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

    for asesor, subdf in df.groupby(advisor_column, dropna=False):
        analyzed_df = add_duplicate_analysis(subdf)
        summary_rows.append(build_summary_row(asesor, analyzed_df))
        vendor_sheets.append((safe_sheet_name(asesor), deduplicate_vendor_sheet(analyzed_df)))

    summary_df = pd.DataFrame(summary_rows)
    summary_df["_sort_cod_asesor"] = summary_df["Cod.Asesor"].apply(
        lambda value: "" if pd.isna(value) else str(value)
    )
    summary_df = summary_df.sort_values(by="_sort_cod_asesor", na_position="last").drop(
        columns="_sort_cod_asesor"
    )
    summary_df["Porcentaje_Duplicados"] = summary_df["Porcentaje_Duplicados"].fillna(0)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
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
