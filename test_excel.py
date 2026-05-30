import pandas as pd
df = pd.read_excel('mapa-uraba/MAESTRA URABA.xlsx')
print(f"Total rows in Excel: {len(df)}")
df["Coordenada Y"] = pd.to_numeric(df["Coordenada Y"], errors="coerce")
df["Coordenada X"] = pd.to_numeric(df["Coordenada X"], errors="coerce")
missing_coords = df[df["Coordenada Y"].isna() | df["Coordenada X"].isna()]
print(f"Rows missing coords: {len(missing_coords)}")
out_of_bounds = df[~df["Coordenada Y"].isna() & ~df["Coordenada X"].isna() & (~df["Coordenada Y"].between(-90, 90) | ~df["Coordenada X"].between(-180, 180))]
print(f"Rows out of bounds: {len(out_of_bounds)}")
if len(missing_coords) > 0:
    print("Missing coords info:")
    print(missing_coords[["Cod Cliente", "Nombre Cliente", "Coordenada Y", "Coordenada X"]])
