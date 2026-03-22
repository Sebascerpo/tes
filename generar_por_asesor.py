import re
import unicodedata
from pathlib import Path


TOKEN_RE = re.compile(r"[A-Z]+|\d+")

STREET_TYPE_MAP = {
    "AK": "AK",
    "AUT": "AU",
    "AUTOPISTA": "AU",
    "AV": "AV",
    "AVENIDA": "AV",
    "CALLE": "CL",
    "CAR": "CR",
    "CARRERA": "CR",
    "CL": "CL",
    "CLL": "CL",
    "CRA": "CR",
    "CR": "CR",
    "DG": "DG",
    "DIAGONAL": "DG",
    "KR": "CR",
    "KRA": "CR",
    "TRV": "TV",
    "TRANSVERSAL": "TV",
    "TV": "TV",
}

STREET_TYPES = set(STREET_TYPE_MAP.values())
SEPARATOR_TOKENS = {"N", "NO", "NRO", "NUM", "NUMERO"}
COMPLEMENT_TOKENS = {
    "APARTAESTUDIO",
    "APTO",
    "APARTAMENTO",
    "BARRIO",
    "BGA",
    "BL",
    "BLOQUE",
    "BLQ",
    "BQ",
    "CASA",
    "ETAPA",
    "FINCA",
    "INT",
    "INTERIOR",
    "LC",
    "LOCAL",
    "LOC",
    "LOTE",
    "MZ",
    "MANZANA",
    "OF",
    "OFICINA",
    "PARQUEADERO",
    "PISO",
    "TORRE",
    "TO",
}
VALID_QUALIFIERS = {
    "BIS",
    "ESTE",
    "NORTE",
    "OCC",
    "OCCIDENTE",
    "OESTE",
    "ORIENTE",
    "SUR",
}
INVALID_SHORT_WORDS = {"AL", "DE", "DEL", "EL", "EN", "LA", "LAS", "LOS", "NO", "Y"}


def safe_sheet_name(name: str) -> str:
    name = str(name)
    for ch in r"[]:*?/\\":
        name = name.replace(ch, "_")
    name = name.strip()
    return name[:31] if name else "SIN_ASESOR"


def normalize_text(value: object) -> str:
    if value is None:
        return ""

    text = str(value).strip()
    if not text or text.lower() == "nan":
        return ""

    text = unicodedata.normalize("NFKD", text)
    text = text.encode("ascii", "ignore").decode("ascii")
    text = text.upper()
    text = re.sub(r"[#.,;:()/_-]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_tokens(address: object) -> list[str]:
    text = normalize_text(address)
    if not text:
        return []

    tokens = TOKEN_RE.findall(text)
    return [STREET_TYPE_MAP.get(token, token) for token in tokens]


def is_valid_qualifier(token: str) -> bool:
    if token in VALID_QUALIFIERS:
        return True
    return 1 <= len(token) <= 2 and token not in INVALID_SHORT_WORDS


def build_address_key(address: object) -> str:
    tokens = normalize_tokens(address)
    if not tokens:
        return ""
    if not any(token.isdigit() for token in tokens):
        return ""

    prefix = ""
    index = 0
    if tokens[0] in STREET_TYPES:
        prefix = tokens[0]
        index = 1

    components: list[str] = []
    current: list[str] = []
    current_has_number = False

    while index < len(tokens):
        token = tokens[index]

        if token in SEPARATOR_TOKENS:
            index += 1
            continue

        if token in COMPLEMENT_TOKENS and current_has_number:
            break

        if token.isdigit():
            if not current:
                current = [token]
                current_has_number = True
            elif len(current) == 1 and current[0] in STREET_TYPES and not current_has_number:
                current.append(token)
                current_has_number = True
            else:
                components.append("".join(current))
                if len(components) == 3:
                    break
                current = [token]
                current_has_number = True
            index += 1
            continue

        if token in STREET_TYPES:
            if not current:
                current = [token]
                current_has_number = False
            elif current_has_number:
                components.append("".join(current))
                if len(components) == 3:
                    break
                current = [token]
                current_has_number = False
            else:
                current.append(token)
            index += 1
            continue

        if not current:
            index += 1
            continue

        if current_has_number and is_valid_qualifier(token):
            current.append(token)
            index += 1
            continue

        if not current_has_number:
            current.append(token)
            index += 1
            continue

        if len(components) + 1 < 3:
            index += 1
            continue

        break

    if current and current_has_number and len(components) < 3:
        components.append("".join(current))

    if len(components) < 2:
        return normalize_text(address)

    key_parts = []
    if prefix:
        key_parts.append(prefix)
    key_parts.extend(components[:3])
    return " ".join(key_parts)


def add_duplicate_analysis(df):
    result = df.copy()
    result["Direccion_Normalizada"] = result["Direccion"].apply(normalize_text)
    result["Direccion_Base"] = result["Direccion"].apply(build_address_key)

    counts = result["Direccion_Base"].value_counts()
    result["Cantidad_Duplicados_Direccion"] = result["Direccion_Base"].map(counts).fillna(0).astype(int)
    result["Duplicado_Direccion"] = result.apply(
        lambda row: "SI"
        if row["Direccion_Base"] and row["Cantidad_Duplicados_Direccion"] > 1
        else "NO",
        axis=1,
    )
    result["Grupo_Duplicado_Direccion"] = result["Direccion_Base"].where(
        result["Duplicado_Direccion"] == "SI",
        "",
    )

    if "Direccion" in result.columns:
        direccion_index = result.columns.get_loc("Direccion") + 1
        ordered_columns = list(result.columns)
        for column in [
            "Direccion_Normalizada",
            "Direccion_Base",
            "Duplicado_Direccion",
            "Cantidad_Duplicados_Direccion",
            "Grupo_Duplicado_Direccion",
        ]:
            ordered_columns.remove(column)
        ordered_columns[direccion_index:direccion_index] = [
            "Direccion_Normalizada",
            "Direccion_Base",
            "Duplicado_Direccion",
            "Cantidad_Duplicados_Direccion",
            "Grupo_Duplicado_Direccion",
        ]
        result = result[ordered_columns]

    return result


def main() -> None:
    import pandas as pd

    base_dir = Path(__file__).resolve().parent
    input_file = base_dir / "base-de-datos-nkm.xlsx"
    output_file = base_dir / "clientes_por_asesor.xlsx"

    df = pd.read_excel(input_file)

    advisor_column = "Cod.Asesor"
    address_column = "Direccion"

    if advisor_column not in df.columns:
        raise ValueError(f"No existe la columna '{advisor_column}' en el archivo.")
    if address_column not in df.columns:
        raise ValueError(f"No existe la columna '{address_column}' en el archivo.")

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        for asesor, subdf in df.groupby(advisor_column, dropna=False):
            analyzed_df = add_duplicate_analysis(subdf)
            sheet = safe_sheet_name(asesor)
            analyzed_df.to_excel(writer, sheet_name=sheet, index=False)

            worksheet = writer.sheets[sheet]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

    print(f"Archivo generado: {output_file}")


if __name__ == "__main__":
    main()
