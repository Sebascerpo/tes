from pathlib import Path

import pandas as pd

from generar_por_asesor import build_address_key, normalize_text


ILLEGAL_EXCEL_CHARS = "".join(
    chr(code) for code in list(range(0, 9)) + [11, 12] + list(range(14, 32))
)


def clean_text(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def sanitize_excel_value(value: object) -> object:
    if isinstance(value, str):
        return value.translate({ord(char): None for char in ILLEGAL_EXCEL_CHARS})
    return value


def sanitize_dataframe_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    return df.apply(lambda column: column.map(sanitize_excel_value))


def normalize_document(value: object) -> str:
    text = clean_text(value)
    digits = "".join(char for char in text if char.isdigit())
    return digits


def choose_best_name(*values: object) -> str:
    for value in values:
        normalized = normalize_text(value)
        if normalized:
            return normalized
    return ""


def choose_best_address(value: object) -> tuple[str, str]:
    address_norm = normalize_text(value)
    address_key = build_address_key(value)
    return address_norm, address_key


def prepare_nkm(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    result["doc_key"] = result["Documento"].apply(normalize_document)
    result["name_key"] = result.apply(
        lambda row: choose_best_name(
            row.get("Razon Social", ""),
            row.get("Nombre Cliente", ""),
        ),
        axis=1,
    )
    result["alt_name_key"] = result.get("Nombre negocio", pd.Series("", index=result.index)).apply(normalize_text)
    address_parts = result["Direccion"].apply(choose_best_address)
    result["address_norm"] = address_parts.apply(lambda item: item[0])
    result["address_key"] = address_parts.apply(lambda item: item[1])
    result["match_name_address_key"] = result.apply(
        lambda row: f"{row['name_key']}|{row['address_key'] or row['address_norm']}"
        if row["name_key"] and (row["address_key"] or row["address_norm"])
        else "",
        axis=1,
    )
    result["match_alt_address_key"] = result.apply(
        lambda row: f"{row['alt_name_key']}|{row['address_key'] or row['address_norm']}"
        if row["alt_name_key"] and (row["address_key"] or row["address_norm"])
        else "",
        axis=1,
    )
    return result


def prepare_base(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    result["doc_key"] = result["NIT"].apply(normalize_document)
    result["name_key"] = result["Cliente"].apply(normalize_text)
    result["alt_name_key"] = result["Nombre Común"].apply(normalize_text)
    address_parts = result["Dirección"].apply(choose_best_address)
    result["address_norm"] = address_parts.apply(lambda item: item[0])
    result["address_key"] = address_parts.apply(lambda item: item[1])
    result["match_name_address_key"] = result.apply(
        lambda row: f"{row['name_key']}|{row['address_key'] or row['address_norm']}"
        if row["name_key"] and (row["address_key"] or row["address_norm"])
        else "",
        axis=1,
    )
    result["match_alt_address_key"] = result.apply(
        lambda row: f"{row['alt_name_key']}|{row['address_key'] or row['address_norm']}"
        if row["alt_name_key"] and (row["address_key"] or row["address_norm"])
        else "",
        axis=1,
    )
    return result


def build_lookup(df: pd.DataFrame, key_columns: list[str]) -> dict[str, list[int]]:
    lookup: dict[str, list[int]] = {}
    for key_column in key_columns:
        for index, value in df[key_column].items():
            if not value:
                continue
            lookup.setdefault(value, []).append(index)
    return lookup


def score_candidate(source_row: pd.Series, target_row: pd.Series) -> int:
    score = 0
    if source_row["doc_key"] and source_row["doc_key"] == target_row["doc_key"]:
        score += 100
    if source_row["name_key"] and source_row["name_key"] in {target_row["name_key"], target_row["alt_name_key"]}:
        score += 20
    if source_row["alt_name_key"] and source_row["alt_name_key"] in {target_row["name_key"], target_row["alt_name_key"]}:
        score += 12
    if source_row["address_key"] and source_row["address_key"] == target_row["address_key"]:
        score += 15
    elif source_row["address_norm"] and source_row["address_norm"] == target_row["address_norm"]:
        score += 10
    return score


def find_best_match(source_row: pd.Series, target_df: pd.DataFrame, candidates: list[int]) -> tuple[int | None, int]:
    if not candidates:
        return None, 0

    best_index = None
    best_score = -1
    for index in candidates:
        target_row = target_df.loc[index]
        score = score_candidate(source_row, target_row)
        if score > best_score:
            best_score = score
            best_index = index
    return best_index, best_score


def classify_match(source_row: pd.Series, target_row: pd.Series) -> str:
    if source_row["doc_key"] and source_row["doc_key"] == target_row["doc_key"]:
        return "Documento exacto"
    if source_row["match_name_address_key"] and source_row["match_name_address_key"] in {
        target_row["match_name_address_key"],
        target_row["match_alt_address_key"],
    }:
        return "Nombre y direccion exactos"
    if source_row["match_alt_address_key"] and source_row["match_alt_address_key"] in {
        target_row["match_name_address_key"],
        target_row["match_alt_address_key"],
    }:
        return "Nombre comercial y direccion exactos"
    return "Sin clasificar"


def compare_rows(source_df: pd.DataFrame, target_df: pd.DataFrame, source_kind: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    target_doc_lookup = build_lookup(target_df, ["doc_key"])
    target_name_address_lookup = build_lookup(target_df, ["match_name_address_key", "match_alt_address_key"])

    matched_rows: list[dict[str, object]] = []
    unmatched_rows: list[dict[str, object]] = []

    for _, row in source_df.iterrows():
        candidate_indexes: list[int] = []
        if row["doc_key"]:
            candidate_indexes = target_doc_lookup.get(row["doc_key"], [])
        if not candidate_indexes:
            for key in [row["match_name_address_key"], row["match_alt_address_key"]]:
                if key and key in target_name_address_lookup:
                    candidate_indexes = target_name_address_lookup[key]
                    break

        best_index, best_score = find_best_match(row, target_df, candidate_indexes)
        if best_index is None or best_score <= 0:
            unmatched_rows.append(row.to_dict())
            continue

        target_row = target_df.loc[best_index]
        match_info = {
            "Metodo_Cruce": classify_match(row, target_row),
            "Documento_Coincide": "SI" if row["doc_key"] and row["doc_key"] == target_row["doc_key"] else "NO",
            "Nombre_Coincide": "SI"
            if row["name_key"] and row["name_key"] in {target_row["name_key"], target_row["alt_name_key"]}
            else "NO",
            "Direccion_Coincide": "SI"
            if row["address_key"] and row["address_key"] == target_row["address_key"]
            or row["address_norm"] and row["address_norm"] == target_row["address_norm"]
            else "NO",
            "Puntaje_Match": best_score,
        }

        if source_kind == "nkm":
            match_info.update(
                {
                    "NKM_Cod_Cliente": clean_text(row.get("Cod Cliente", "")),
                    "NKM_Documento": clean_text(row.get("Documento", "")),
                    "NKM_Nombre": clean_text(row.get("Nombre Cliente", "")),
                    "NKM_Razon_Social": clean_text(row.get("Razon Social", "")),
                    "NKM_Direccion": clean_text(row.get("Direccion", "")),
                    "NKM_Canal": clean_text(row.get("Canal", "")),
                    "NKM_Cod_Asesor": clean_text(row.get("Cod.Asesor", "")),
                    "BASE_Cod_Cliente": clean_text(target_row.get("Cod Cliente", "")),
                    "BASE_NIT": clean_text(target_row.get("NIT", "")),
                    "BASE_Cliente": clean_text(target_row.get("Cliente", "")),
                    "BASE_Nombre_Comun": clean_text(target_row.get("Nombre Común", "")),
                    "BASE_Direccion": clean_text(target_row.get("Dirección", "")),
                    "BASE_Canal": clean_text(target_row.get("Canal", "")),
                    "BASE_Asesor": clean_text(target_row.get("Asesor", "")),
                }
            )
        else:
            match_info.update(
                {
                    "BASE_Cod_Cliente": clean_text(row.get("Cod Cliente", "")),
                    "BASE_NIT": clean_text(row.get("NIT", "")),
                    "BASE_Cliente": clean_text(row.get("Cliente", "")),
                    "BASE_Nombre_Comun": clean_text(row.get("Nombre Común", "")),
                    "BASE_Direccion": clean_text(row.get("Dirección", "")),
                    "BASE_Canal": clean_text(row.get("Canal", "")),
                    "BASE_Asesor": clean_text(row.get("Asesor", "")),
                    "NKM_Cod_Cliente": clean_text(target_row.get("Cod Cliente", "")),
                    "NKM_Documento": clean_text(target_row.get("Documento", "")),
                    "NKM_Nombre": clean_text(target_row.get("Nombre Cliente", "")),
                    "NKM_Razon_Social": clean_text(target_row.get("Razon Social", "")),
                    "NKM_Direccion": clean_text(target_row.get("Direccion", "")),
                    "NKM_Canal": clean_text(target_row.get("Canal", "")),
                    "NKM_Cod_Asesor": clean_text(target_row.get("Cod.Asesor", "")),
                }
            )

        matched_rows.append(match_info)

    return pd.DataFrame(matched_rows), pd.DataFrame(unmatched_rows)


def build_summary(
    nkm_df: pd.DataFrame,
    base_df: pd.DataFrame,
    matches_from_nkm: pd.DataFrame,
    only_nkm: pd.DataFrame,
    only_base: pd.DataFrame,
) -> pd.DataFrame:
    summary = [
        {
            "Indicador": "Filas NKM",
            "Valor": len(nkm_df),
        },
        {
            "Indicador": "Filas base-de-datos",
            "Valor": len(base_df),
        },
        {
            "Indicador": "Coincidencias confiables encontradas desde NKM",
            "Valor": len(matches_from_nkm),
        },
        {
            "Indicador": "Clientes NKM sin coincidencia confiable en base-de-datos",
            "Valor": len(only_nkm),
        },
        {
            "Indicador": "Clientes base-de-datos sin coincidencia confiable en NKM",
            "Valor": len(only_base),
        },
    ]

    if not matches_from_nkm.empty:
        for method, count in matches_from_nkm["Metodo_Cruce"].value_counts().items():
            summary.append(
                {
                    "Indicador": f"Coincidencias por metodo: {method}",
                    "Valor": int(count),
                }
            )

    return pd.DataFrame(summary)


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    nkm_file = base_dir / "base-de-datos-nkm.xlsx"
    base_file = base_dir / "base-de-datos.xls"
    output_file = base_dir / "comparacion_base_de_datos_vs_nkm.xlsx"

    nkm_raw = pd.read_excel(nkm_file)
    base_raw = pd.read_excel(base_file)

    nkm = prepare_nkm(nkm_raw)
    base = prepare_base(base_raw)

    matches_from_nkm, only_nkm = compare_rows(nkm, base, source_kind="nkm")
    matches_from_base, only_base = compare_rows(base, nkm, source_kind="base")

    summary_df = build_summary(nkm, base, matches_from_nkm, only_nkm, only_base)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        sanitize_dataframe_for_excel(summary_df).to_excel(writer, sheet_name="Resumen", index=False)
        sanitize_dataframe_for_excel(matches_from_nkm).to_excel(writer, sheet_name="Coincidencias", index=False)
        sanitize_dataframe_for_excel(only_nkm).to_excel(writer, sheet_name="Solo En NKM", index=False)
        sanitize_dataframe_for_excel(only_base).to_excel(writer, sheet_name="Solo En Base", index=False)
        sanitize_dataframe_for_excel(matches_from_base).to_excel(
            writer,
            sheet_name="Coincidencias Desde Base",
            index=False,
        )

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

    print(f"Archivo generado: {output_file}")
    print(f"Coincidencias confiables: {len(matches_from_nkm)}")
    print(f"Solo en NKM: {len(only_nkm)}")
    print(f"Solo en base-de-datos: {len(only_base)}")


if __name__ == "__main__":
    main()
