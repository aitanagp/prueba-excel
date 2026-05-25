import pandas as pd
import json
import os
import numpy as np

def excel_a_json(ruta_excel, id_cliente):
    # Asegurar que existe la carpeta clientes
    if not os.path.exists('clientes'):
        os.makedirs('clientes')

    # 1. Leer los KPI de la pestaña DASHBOARD de forma dinámica
    df_dash = pd.read_excel(ruta_excel, sheet_name="DASHBOARD", header=None)
    
    # Limpiamos espacios para evitar fallos de lectura
    df_dash = df_dash.map(lambda s: str(s).strip() if pd.notnull(s) else s)

    def buscar_valor_kpi(texto_cabecera):
        for r in range(len(df_dash)):
            for c in range(df_dash.shape[1]):
                celda = str(df_dash.iloc[r, c])
                if texto_cabecera in celda:
                    val = df_dash.iloc[r + 1, c]
                    return float(val)
        return 0.0

    def buscar_porcentaje_kpi(texto):
        val = buscar_valor_kpi(texto)
        return val * 100 if val <= 1 else val

    kpis = {
        "nombre_negocio": "Mi Negocio de Alimentación",
        "ingresos_anuales": buscar_valor_kpi("INGRESOS ANUALES"),
        "margen_bruto_pct": buscar_porcentaje_kpi("MARGEN BRUTO %"), 
        "ebitda_anual": buscar_valor_kpi("EBITDA ANUAL"),
        "resultado_neto": buscar_valor_kpi("RESULTADO NETO"),
        "punto_muerto_mes": buscar_valor_kpi("PUNTO MUERTO/MES")
    }
    
    # 2. Leer la evolución mensual de la pestaña P&L MENSUAL de forma robusta
    df_pl = pd.read_excel(ruta_excel, sheet_name="P&L MENSUAL", header=2)
    df_pl.columns = df_pl.columns.str.strip()
    df_pl['CONCEPTO'] = df_pl['CONCEPTO'].astype(str).str.strip()
    
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    
    # Para los ingresos mensuales, como la celda "INGRESOS" principal está vacía,
    # sumamos dinámicamente las subfamilias que cuelgan de ella (5ª Gama, 4ª Gama, Carnes, Pescados...)
    # O buscamos el total real del año de la fila de totales de otra pestaña si fuera necesario.
    # Vamos a hacerlo sumando las subfamilias del P&L que contienen datos numéricos válidos en Enero.
    
    subfamilias = ["5ª Gama", "4ª Gama", "Carnes frescas", "Pescados frescos", "Fiambres", "Carnes congeladas", "Pescados congelados", "Platos cocinados", "Especias", "Sala", "Super Sweet", "Súper Energía", "Super Veggie", "Bebidas", "Super Tolerable", "Vending"]
    
    # Inicializamos diccionario de ingresos por mes a cero
    ingresos_por_mes = {mes: 0.0 for mes in meses}
    
    for idx, row in df_pl.iterrows():
        concepto = row['CONCEPTO']
        # Si la fila corresponde a una de nuestras líneas de producto, sumamos sus meses
        if any(sub in concepto for sub in subfamilias) and not "TOTAL" in concepto:
            for mes in meses:
                try:
                    val = float(row[mes])
                    if not np.isnan(val):
                        ingresos_por_mes[mes] += val
                except:
                    pass

    # Si por algún motivo la suma da 0, intentamos extraer los ingresos desde el TOTAL de la fila de arriba directamente
    if sum(ingresos_por_mes.values()) == 0:
        # Alternativa extrema: leer los ingresos mensuales desde la pestaña CASH FLOW que viene muy limpia
        df_cf = pd.read_excel(ruta_excel, sheet_name="CASH FLOW", header=2)
        df_cf.columns = df_cf.columns.str.strip()
        df_cf['CONCEPTO'] = df_cf['CONCEPTO'].astype(str).str.strip()
        fila_ing = df_cf[df_cf['CONCEPTO'].str.contains("Cobros de clientes|ingresos", case=False, na=False)].iloc[0]
        for mes in meses:
            ingresos_por_mes[mes] = float(fila_ing[mes])

    # Buscamos la fila de EBITDA mensual
    fila_ebitda = df_pl[df_pl['CONCEPTO'].str.contains("EBITDA", case=False, na=False)].iloc[0]
    
    evolucion_mensual = []
    for mes in meses:
        ebitda_val = float(fila_ebitda[mes])
        evolucion_mensual.append({
            "mes": mes,
            "ingresos": ingresos_por_mes[mes],
            "ebitda": 0.0 if np.isnan(ebitda_val) else ebitda_val
        })
        
    # 3. Consolidar estructura
    datos_finales = {
        "id": id_cliente,
        "kpis": kpis,
        "mensual": evolucion_mensual
    }
    
    # Guardar limpiando cualquier posible valor NaN residual
    def limpiar_nan(obj):
        if isinstance(obj, dict):
            return {k: limpiar_nan(v) for k, v in obj.items()}
        elif isinstance(obj, list):
            return [limpiar_nan(v) for v in obj]
        elif isinstance(obj, float) and np.isnan(obj):
            return 0.0
        return obj

    datos_finales = limpiar_nan(datos_finales)

    with open(f"clientes/{id_cliente}.json", "w", encoding="utf-8") as f:
        json.dump(datos_finales, f, indent=4, ensure_ascii=False)
        
    print(f"✅ Archivo JSON corregido y generado para el ID: {id_cliente}")

# EJECUCIÓN
excel_a_json("PlanViabilidad_Alimentacion.xlsx", "4a8b2c")