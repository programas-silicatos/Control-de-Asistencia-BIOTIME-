import pandas as pd

emp = pd.read_csv("empleados_departamento_normalizado.csv", encoding="utf-8-sig")
tur = pd.read_csv("turnos_catalogo_normalizado.csv", encoding="utf-8-sig")

emp["id_departamento"] = emp["id_departamento"].astype(str).str.strip()
tur["id_departamento"] = tur["id_departamento"].astype(str).str.strip()

print("Ejemplos emp:", emp["id_departamento"].dropna().unique()[:20])
print("Ejemplos tur:", tur["id_departamento"].dropna().unique()[:20])

# ¿Cuántos deptos del empleado existen en catálogo?
emp_set = set(emp["id_departamento"].dropna().unique())
tur_set = set(tur["id_departamento"].dropna().unique())
print("Intersección:", len(emp_set & tur_set), "de", len(emp_set))
