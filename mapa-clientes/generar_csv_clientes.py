from pathlib import Path

import pandas as pd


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


def format_visit_days(days: list[str]) -> str:
    if not days:
        return "Sin definir"
    if days == ["LU", "MA", "MI", "JU", "VI", "SA"]:
        return "Ruta completa"
    return ", ".join(DAY_MAP[day] for day in days)


def build_popup_name(row: pd.Series) -> str:
    for field in ["Nombre negocio", "Razon Social", "Nombre Cliente"]:
        value = clean_text(row.get(field, ""))
        if value:
            return value
    return "Cliente sin nombre"


def main() -> None:
    project_dir = Path(__file__).resolve().parent.parent
    input_candidates = [
        project_dir / "base-de-datos-nkm.xlsx",
        project_dir / "base-de-datos-NKM.xlsx",
        project_dir / "clientes_por_asesor_depurado.xlsx",
    ]
    input_file = next((path for path in input_candidates if path.exists()), None)
    if input_file is None:
        raise FileNotFoundError(
            "No se encontró una base de clientes válida. Esperaba base-de-datos-nkm.xlsx, "
            "base-de-datos-NKM.xlsx o clientes_por_asesor_depurado.xlsx en la raiz del proyecto."
        )
    output_file = Path(__file__).resolve().parent / "clientes_mapa.csv"

    usecols = [
        "Cod Cliente",
        "Nombre Cliente",
        "Documento",
        "Razon Social",
        "Nombre negocio",
        "Direccion",
        "Ciudad",
        "Barrio",
        "Telefono",
        "Cod.Asesor",
        "Asesor",
        "Dias de visita",
        "Frecuencia visita",
        "Canal",
        "Estado",
        "Coordenada Y",
        "Coordenada X",
    ]

    df = pd.read_excel(input_file, usecols=usecols)
    df["Coordenada Y"] = pd.to_numeric(df["Coordenada Y"], errors="coerce")
    df["Coordenada X"] = pd.to_numeric(df["Coordenada X"], errors="coerce")
    df = df.dropna(subset=["Coordenada Y", "Coordenada X"]).copy()
    df = df[df["Coordenada Y"].between(-90, 90) & df["Coordenada X"].between(-180, 180)].copy()

    df["dias_lista"] = df["Dias de visita"].apply(parse_visit_days)
    df["dias_visita_codigo"] = df["dias_lista"].apply(lambda days: "-".join(days) if days else "SIN_DIA")
    df["dias_visita_label"] = df["dias_lista"].apply(format_visit_days)
    df["cliente_label"] = df.apply(build_popup_name, axis=1)

    for day in DAY_ORDER:
        df[f"visita_{day.lower()}"] = df["dias_lista"].apply(lambda days, current=day: int(current in days))

    export_df = pd.DataFrame(
        {
            "cliente_id": df["Cod Cliente"].apply(clean_text),
            "cliente_label": df["cliente_label"],
            "nombre_cliente": df["Nombre Cliente"].apply(clean_text),
            "documento": df["Documento"].apply(clean_text),
            "razon_social": df["Razon Social"].apply(clean_text),
            "nombre_negocio": df["Nombre negocio"].apply(clean_text),
            "direccion": df["Direccion"].apply(clean_text),
            "ciudad": df["Ciudad"].apply(clean_text),
            "barrio": df["Barrio"].apply(clean_text),
            "telefono": df["Telefono"].apply(clean_text),
            "canal": df["Canal"].apply(clean_text),
            "estado": df["Estado"].apply(clean_text),
            "frecuencia_visita": df["Frecuencia visita"].apply(clean_text),
            "cod_asesor": df["Cod.Asesor"].apply(clean_text),
            "asesor": df["Asesor"].apply(clean_text),
            "dias_visita_raw": df["Dias de visita"].apply(clean_text),
            "dias_visita_codigo": df["dias_visita_codigo"],
            "dias_visita_label": df["dias_visita_label"],
            "visita_lu": df["visita_lu"],
            "visita_ma": df["visita_ma"],
            "visita_mi": df["visita_mi"],
            "visita_ju": df["visita_ju"],
            "visita_vi": df["visita_vi"],
            "visita_sa": df["visita_sa"],
            "visita_do": df["visita_do"],
            "latitud": df["Coordenada Y"].round(6),
            "longitud": df["Coordenada X"].round(6),
        }
    )

    export_df = export_df.sort_values(
        by=["cod_asesor", "dias_visita_codigo", "cliente_label"],
        kind="stable",
    ).reset_index(drop=True)

    output_file.parent.mkdir(parents=True, exist_ok=True)
    export_df.to_csv(output_file, index=False, encoding="utf-8")

    print(f"CSV generado: {output_file}")
    print(f"Clientes exportados: {len(export_df)}")


if __name__ == "__main__":
    main()
