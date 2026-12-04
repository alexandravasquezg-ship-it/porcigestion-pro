
# -*- coding: utf-8 -*-
"""
PorciGestión Pro v4.1 — Control integral porcino (Versión Final de Producción)
Despliegue: Streamlit Cloud (público). Los trabajadores solo necesitan la URL
(y el PIN si lo configuras en Secrets). Las credenciales de Google viven en
.streamlit/secrets.toml y NUNCA se exponen al trabajador.
"""
from concurrent.futures import ThreadPoolExecutor, as_completed
import hashlib
import hmac
import json
import re
import time
import zipfile
from datetime import datetime, timedelta
from io import BytesIO
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fpdf import FPDF
from fpdf.enums import XPos, YPos
from streamlit_gsheets import GSheetsConnection

st.set_page_config(
    page_title="PorciGestión Pro v4.1 | Control Integral Porcino",
    page_icon="🐽",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .main-header {font-size: 2rem; font-weight: 800; color: #1E8449; margin-bottom: 0.2rem;}
    .sub-header {font-size: 1rem; color: #566573; margin-bottom: 1.5rem;}
</style>
""", unsafe_allow_html=True)

TZ = ZoneInfo("America/Bogota")


def ahora():
    return datetime.now(TZ)


hoy = ahora().date()

conn = st.connection("gsheets", type=GSheetsConnection)

# ==============================================================================
# LISTAS MAESTRAS Y ESQUEMA DE HOJAS
# ==============================================================================
RAZAS_SEMEN = [
    "PIC 337", "PIC 337 Superior", "PIC 408", "PIC 410",
    "Pietrain", "Duroc", "Large White", "Landrace", "L02 PIC", "L03 PIC",
]
RAZAS_MARRANAS = [
    "L02 PIC", "L03 PIC", "Camborough PIC", "F1 (Landrace x Yorkshire)",
    "Landrace", "Large White", "PIC 337", "PIC 337 Superior",
    "PIC 408", "PIC 410", "Pietrain", "Duroc",
]

PROGRAMA_FASES_BASE = [
    {"fase": "Fase 0", "duracion": 7, "peso_ini": 6.2, "peso_fin": 7.8, "kg_cerdo": 1.2, "siguiente": "Fase 1"},
    {"fase": "Fase 1", "duracion": 7, "peso_ini": 7.8, "peso_fin": 10.2, "kg_cerdo": 2.0, "siguiente": "Fase 2"},
    {"fase": "Fase 2", "duracion": 10, "peso_ini": 10.2, "peso_fin": 14.5, "kg_cerdo": 5.0, "siguiente": "Iniciación"},
    {"fase": "Iniciación", "duracion": 25, "peso_ini": 14.5, "peso_fin": 30.0, "kg_cerdo": 21.0, "siguiente": "Prelevante"},
    {"fase": "Prelevante", "duracion": 20, "peso_ini": 30.0, "peso_fin": 46.0, "kg_cerdo": 27.0, "siguiente": "Levante"},
    {"fase": "Levante", "duracion": 22, "peso_ini": 46.0, "peso_fin": 68.0, "kg_cerdo": 40.0, "siguiente": "Engorde"},
    {"fase": "Engorde", "duracion": 20, "peso_ini": 68.0, "peso_fin": 92.0, "kg_cerdo": 40.0, "siguiente": "Finalizador"},
    {"fase": "Finalizador", "duracion": 21, "peso_ini": 92.0, "peso_fin": 120.0, "kg_cerdo": 80.0, "siguiente": "Venta / Mercado (120 kg)"},
]

LISTA_CONCENTRADOS = [
    "Fase 0", "Fase 1", "Fase 2", "Iniciación", "Prelevante", "Levante",
    "Engorde", "Finalizador", "Gestación", "Lactancia",
]

ESQUEMA_HOJAS = {
    "Reproductores": [
        "ID_Animal", "Tipo", "Linea_Genetica", "Banda", "Padre_ID", "Madre_ID",
        "Partos", "Abortos", "Repeticiones", "Estado", "Racion_Diaria_Kg",
        "Costo_Acumulado_Ciclo", "Fecha_Ultimo_Cambio_Estado", "Observaciones",
    ],
    "Reproduccion": [
        "ID_Evento", "ID_Cerda", "Raza_Cerda", "Banda", "Fecha_Servicio", "Tipo_Servicio",
        "Macho_O_Semen", "Uso_Recelador", "Costo_Servicio", "Fecha_Eco_28d",
        "Estado_Prenez", "Fecha_Prob_Parto", "Fecha_Real_Parto", "Nacidos_Vivos",
        "Mortinatos", "Momias", "Nombre_Lote_Asignado", "Fecha_Prob_Destete",
        "Destetados_Reales", "Peso_Destete_Total_Kg", "Costo_Por_Lechon",
    ],
    "Lotes_Engorde": [
        "ID_Lote", "Madre_Origen", "Raza_Cruce", "Corral", "Etapa", "Fecha_Inicio",
        "Edad_Inicial_Dias", "Cant_Inicial", "Cant_Actual", "Peso_Prom_Inicial_Kg",
        "Peso_Prom_Actual_Kg", "Kg_Alimento_Consumido", "Costo_Inicial_Lechones",
        "Costo_Alimento", "Costo_Sanidad", "Estado",
    ],
    "Bodega": [
        "ID_Compra", "Fecha", "Categoria_Insumo", "Nombre_Insumo", "Presentacion",
        "Unidades_Compradas", "Contenido_Por_Unidad", "Unidad_Medida", "Precio_Unitario",
        "Costo_Por_Medida", "Saldo_Disponible",
    ],
    "Consumo_Alimento": [
        "Fecha", "Destino_Tipo", "ID_Destino", "Tipo_Concentrado", "Kilos_Servidos", "Costo_Total",
        "ID_Consumo", "Registrado_Por", "Estado_Registro", "Detalle_Reversion",
    ],
    "Sanidad_Eventos": [
        "Fecha", "ID_Destino", "Categoria", "Detalle_Sintoma", "Medicamento",
        "Cantidad_Aplicada", "Unidad_Medida", "Costo", "Dias_Retiro",
        "Fecha_Fin_Retiro", "Estado_Caso",
        "ID_Sanidad", "Registrado_Por", "Estado_Registro", "Detalle_Reversion",
    ],
    "Ventas": [
        "Fecha", "Linea_Negocio", "ID_Origen", "Modalidad", "Cantidad_Animales_O_Unidades",
        "Peso_Pie_O_Kilos", "Peso_Carne_Canal_Kg", "Costo_Sacrificio_O_Flete",
        "Ingreso_Bruto", "Costo_Produccion_Asignado", "Utilidad_Neta",
        "ID_Venta", "Registrado_Por", "Estado_Registro", "Detalle_Reversion",
    ],
    "Inversiones_Gastos": [
        "ID_Movimiento", "Fecha", "Tipo_Movimiento", "Origen_Fondos", "Categoria",
        "Descripcion", "Monto", "Responsable", "Observaciones",
    ],
    "Configuracion": ["Parametro", "Valor", "Descripcion"],
    "Pesajes": ["Fecha", "ID_Lote", "Peso_Prom_Kg", "Cant_Animales", "Registrado_Por"],
    "Auditoria": ["Momento", "Usuario", "Rol", "Accion", "Detalle"],
}
HOJAS_OPCIONALES = {"Pesajes", "Auditoria"}

COLS_ID = {
    "ID_Animal", "ID_Cerda", "ID_Lote", "ID_Destino", "ID_Evento", "ID_Compra", "ID_Origen",
    "ID_Movimiento", "ID_Consumo", "ID_Sanidad", "ID_Venta", "Madre_Origen",
    "Nombre_Lote_Asignado", "Padre_ID", "Madre_ID",
}

COLS_COSTO_OCULTAS = {
    "Reproductores": ["Costo_Acumulado_Ciclo"],
    "Reproduccion": ["Costo_Servicio", "Costo_Por_Lechon"],
    "Lotes_Engorde": ["Costo_Inicial_Lechones", "Costo_Alimento", "Costo_Sanidad"],
    "Sanidad_Eventos": ["Costo"],
    "Consumo_Alimento": ["Costo_Total"],
}

CONFIG_DEFAULT = pd.DataFrame([
    {"Parametro": "Peso_Meta_Kg", "Valor": "120.0", "Descripcion": "Peso objetivo del cerdo finalizado en pie (kg)"},
    {"Parametro": "Edad_Destete_Dias", "Valor": "21", "Descripcion": "Edad estándar de destete (días)"},
    {"Parametro": "Peso_Nacimiento_Prom_Kg", "Valor": "1.4", "Descripcion": "Peso promedio al nacer (kg)"},
    {"Parametro": "Peso_Destete_21d_Kg", "Valor": "6.2", "Descripcion": "Peso objetivo al destete (kg)"},
    {"Parametro": "Margen_Venta_Cuido_Pct", "Valor": "18.0", "Descripcion": "Margen comercial por defecto venta de concentrado (%)"},
    {"Parametro": "Meta_Cerdos_Mes", "Valor": "40", "Descripcion": "Meta final mensual de cerdos vendidos"},
    {"Parametro": "Meta_Intermedia_Cerdos_Mes", "Valor": "20", "Descripcion": "Meta intermedia mensual de cerdos vendidos"},
    {"Parametro": "Meta_Utilidad_Por_Cerdo", "Valor": "200000", "Descripcion": "Utilidad neta objetivo por cerdo ($)"},
    {"Parametro": "Intervalo_Bandas_Dias", "Valor": "15", "Descripcion": "Días entre bandas"},
    {"Parametro": "Numero_Bandas", "Valor": "10", "Descripcion": "Número de bandas en el ciclo"},
    {"Parametro": "Cupo_Max_Cerdas_Banda", "Valor": "2", "Descripcion": "Máximo de cerdas por banda"},
    {"Parametro": "Alerta_Dias_Abiertos", "Valor": "7", "Descripcion": "Días máximos vacía antes de alerta"},
    {"Parametro": "Stock_Min_Concentrado_Kg", "Valor": "120", "Descripcion": "Alerta de stock bajo de concentrado (kg)"},
    {"Parametro": "Stock_Min_Botiquin_Presentaciones", "Valor": "1", "Descripcion": "Alerta botiquín (presentaciones: frascos/cajas)"},
    {"Parametro": "Reserva_Capital_Trabajo", "Valor": "4500000", "Descripcion": "Colchón mínimo de caja ($)"},
    {"Parametro": "Costo_Servicio_IA_Default", "Valor": "45000", "Descripcion": "Costo por defecto de una inseminación ($)"},
])

DIAS_GESTACION = 114
DIAS_CELO_POST_DESTETE = 5
ESTADOS_CICLO_ABIERTO = ["Pendiente Eco", "Preñada", "En Lactancia"]
ESTADOS_INACTIVOS_REP = {"Descartada / Vendida", "Muerta", "Descartada"}


# ==============================================================================
# UTILIDADES BÁSICAS
# ==============================================================================
def parse_fecha(val):
    if val is None:
        return None
    try:
        if pd.isna(val):
            return None
    except Exception:
        pass
    s = str(val).strip()
    if s in ("", "None", "nan", "NaT"):
        return None
    try:
        return pd.to_datetime(s[:10]).date()
    except Exception:
        return None


def num(v, d=0.0):
    try:
        x = float(v)
        return d if np.isnan(x) else x
    except Exception:
        return d


def to_num(series, default=0.0):
    return pd.to_numeric(series, errors="coerce").fillna(default)


def mk(df, col, val):
    return df[col].astype(str).str.strip() == str(val).strip()


def vigentes(df):
    if df is None or df.empty or "Estado_Registro" not in df.columns:
        return df
    return df[df["Estado_Registro"].astype(str).str.strip() != "Anulada"]


def opciones_limpias(serie):
    if serie is None or len(serie) == 0:
        return []
    vals = [str(x).strip() for x in serie.dropna().tolist() if str(x).strip() not in ("", "nan", "None")]
    return list(dict.fromkeys(vals))


def limpiar_df(df, cols):
    if df is None:
        df = pd.DataFrame(columns=cols)
    df = df.copy()
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df = df[cols].astype(object)
    df = df.where(df.notna(), "")
    for c in cols:
        if c in COLS_ID:
            df[c] = (df[c].astype(str).str.strip()
                     .str.replace(r"\.0$", "", regex=True)
                     .replace({"nan": "", "None": "", "NaT": ""}))
        elif c.startswith("Fecha"):
            df[c] = df[c].map(lambda v: (parse_fecha(v).strftime("%Y-%m-%d") if parse_fecha(v) else ""))
    return df.reset_index(drop=True)


def hash_df(df):
    return hashlib.md5(df.astype(str).to_csv(index=False).encode("utf-8")).hexdigest()


def get_config(df_cfg, param, default_val):
    if df_cfg is None or df_cfg.empty:
        return default_val
    fila = df_cfg[df_cfg["Parametro"].astype(str).str.strip() == param]
    if fila.empty:
        return default_val
    try:
        return float(fila.iloc[0]["Valor"])
    except Exception:
        return default_val


def secreto(clave, default=None):
    try:
        return st.secrets.get(clave, default)
    except Exception:
        return default


def generar_siguiente_id(df, col_id, prefijo):
    max_num = 0
    if df is not None and not df.empty and col_id in df.columns:
        for val in df[col_id].dropna().astype(str):
            m = re.search(rf"^{re.escape(prefijo)}-(\d+)", val.strip())
            if m:
                max_num = max(max_num, int(m.group(1)))
    return f"{prefijo}-{max_num + 1:03d}"


def generar_numero_lote_siguiente(df_l):
    max_num = 0
    if df_l is not None and not df_l.empty and "ID_Lote" in df_l.columns:
        for val in df_l["ID_Lote"].dropna().astype(str):
            m = re.search(r"LOTE-(\d+)", val.strip(), flags=re.IGNORECASE)
            if m:
                max_num = max(max_num, int(m.group(1)))
    return max_num + 1


def sumar(df, col_id, val, col, delta):
    m = mk(df, col_id, val)
    df.loc[m, col] = to_num(df.loc[m, col]) + delta


def poner(df, col_id, val, **campos):
    m = mk(df, col_id, val)
    for k, v in campos.items():
        df.loc[m, k] = v


def flash(msg, tipo="success"):
    st.session_state["_flash"] = (tipo, msg)


def mostrar_flash():
    f = st.session_state.pop("_flash", None)
    if f:
        tipo, msg = f
        {"success": st.success, "warning": st.warning, "error": st.error}.get(tipo, st.info)(msg)


def usuario_actual():
    return st.session_state.get("usuario") or "sin_nombre"


def vista(df, hoja):
    d = df.drop(columns=[c for c in ("Detalle_Reversion",) if c in df.columns])
    if not es_admin:
        d = d.drop(columns=[c for c in COLS_COSTO_OCULTAS.get(hoja, []) if c in d.columns])
    return d


# ==============================================================================
# LECTURA PARALELA CONTROLADA Y ESCRITURA CON ROLLBACK ATÓMICO
# ==============================================================================
def _es_hoja_inexistente(e):
    s = str(e).lower()
    return "worksheetnotfound" in s or "not found" in s or "unable to parse range" in s


def _leer_una_hoja(hoja, cols):
    ultimo_err = ""
    for intento in range(3):
        try:
            df = conn.read(worksheet=hoja, ttl=0)
            if df is not None:
                df = df.dropna(how="all")
            df_limpio = limpiar_df(df, cols)
            return hoja, df_limpio, hash_df(df_limpio), None
        except Exception as e:
            ultimo_err = f"Error leyendo hoja '{hoja}': {e}"
            if "429" in str(e) or "Quota" in str(e):
                time.sleep(3.5 * (intento + 1))
            elif _es_hoja_inexistente(e):
                try:
                    conn.create(worksheet=hoja, data=pd.DataFrame(columns=cols))
                    df_limpio = limpiar_df(None, cols)
                    return hoja, df_limpio, hash_df(df_limpio), None
                except Exception as e2:
                    ultimo_err = f"La hoja '{hoja}' no existe y no se pudo crear: {e2}"
                    break
            else:
                time.sleep(1.0)
    if hoja in HOJAS_OPCIONALES:
        df_limpio = limpiar_df(None, cols)
        return hoja, df_limpio, hash_df(df_limpio), None
    return hoja, None, None, ultimo_err


@st.cache_data(ttl=180, show_spinner="Sincronizando datos con Google Sheets...")
def cargar_datos_seguros():
    datos, hashes, errores = {}, {}, []
    with ThreadPoolExecutor(max_workers=3) as executor:
        futuros = [executor.submit(_leer_una_hoja, h, c) for h, c in ESQUEMA_HOJAS.items()]
        for fut in as_completed(futuros):
            hoja, df_l, h_md5, err = fut.result()
            if err:
                errores.append(err)
            else:
                datos[hoja] = df_l
                hashes[hoja] = h_md5
    return datos, hashes, errores


def _leer_fresco(hoja):
    df = conn.read(worksheet=hoja, ttl=0)
    if df is not None:
        df = df.dropna(how="all")
    return limpiar_df(df, ESQUEMA_HOJAS[hoja])


def _escribir(hoja, df):
    ultimo = None
    for i in range(3):
        try:
            conn.update(worksheet=hoja, data=df)
            return
        except Exception as e:
            ultimo = e
            if _es_hoja_inexistente(e):
                try:
                    conn.create(worksheet=hoja, data=df)
                    return
                except Exception as e2:
                    ultimo = e2
            time.sleep(3.0 * (i + 1) if ("429" in str(e) or "Quota" in str(e)) else 1.0)
    raise ultimo


def _registrar_auditoria(accion, detalle):
    try:
        aud = _leer_fresco("Auditoria")
        fila = pd.DataFrame([{
            "Momento": ahora().strftime("%Y-%m-%d %H:%M:%S"),
            "Usuario": usuario_actual(),
            "Rol": st.session_state.get("rol_usuario", ""),
            "Accion": accion,
            "Detalle": str(detalle)[:400],
        }])
        aud = pd.concat([aud, fila], ignore_index=True).tail(3000)
        _escribir("Auditoria", aud)
    except Exception:
        pass


def guardar_hojas_seguro(pares_hoja_df, accion="Registro", detalle=""):
    """
    1) Verifica concurrencia optimista (que nadie haya modificado las hojas destino).
    2) Guarda snapshot previo de cada hoja y ejecuta rollback automático si falla alguna escritura.
    """
    if st.session_state.get("lectura_corrupta", False):
        st.error("🚫 Guardado bloqueado por seguridad: hubo un error al leer Google Sheets.")
        st.stop()
    limpios = [(h, limpiar_df(d, ESQUEMA_HOJAS[h])) for h, d in pares_hoja_df]
    hashes = st.session_state.get("hashes_carga", {})
    snapshots_previos = {}

    for h, _ in limpios:
        try:
            fresco = _leer_fresco(h)
        except Exception as e:
            st.error(f"No se pudo verificar la hoja '{h}' antes de guardar: {e}. No se guardó nada. Intenta de nuevo en unos segundos.")
            st.stop()
        if h in hashes and hash_df(fresco) != hashes[h]:
            st.cache_data.clear()
            st.error(
                f"⚠️ Otra persona modificó la hoja **'{h}'** mientras tenías la pantalla abierta. "
                "**No se guardó nada** para no pisar sus datos. Pulsa **🔄 Sincronizar** y repite la operación."
            )
            st.stop()
        snapshots_previos[h] = fresco

    guardadas = []
    for h, d in limpios:
        try:
            _escribir(h, d)
            guardadas.append(h)
            time.sleep(0.25)
        except Exception as e:
            # Rollback automático de las hojas que alcanzaron a escribirse
            revertidas, fallidas_rb = [], []
            for h_prev in reversed(guardadas):
                try:
                    _escribir(h_prev, snapshots_previos[h_prev])
                    revertidas.append(h_prev)
                except Exception:
                    fallidas_rb.append(h_prev)
            st.cache_data.clear()
            msg_rb = (
                f"Se restauraron automáticamente: `{revertidas}`."
                if not fallidas_rb
                else f"Restauradas: `{revertidas}` | Pendientes de revisión manual: `{fallidas_rb}`."
            )
            st.error(
                f"🚨 Error al guardar la hoja **'{h}'**: {e}\n\n"
                f"Se ejecutó reversión de seguridad. {msg_rb}"
            )
            st.stop()

    _registrar_auditoria(accion, detalle)
    st.cache_data.clear()


def guardar_hoja(hoja, df, accion="Registro", detalle=""):
    guardar_hojas_seguro([(hoja, df)], accion, detalle)


# ==============================================================================
# LÓGICA BIOLÓGICA / NUTRICIONAL
# ==============================================================================
def construir_programa_fases(edad_destete, peso_destete, peso_meta):
    fases, edad_cursor = [], int(edad_destete)
    factor_peso = peso_meta / 120.0
    for idx, f in enumerate(PROGRAMA_FASES_BASE):
        e_ini, e_fin = edad_cursor, edad_cursor + f["duracion"]
        p_ini = peso_destete if idx == 0 else round(f["peso_ini"] * factor_peso, 2)
        p_fin = peso_meta if idx == len(PROGRAMA_FASES_BASE) - 1 else round(f["peso_fin"] * factor_peso, 2)
        fases.append({"fase": f["fase"], "edad_ini": e_ini, "edad_fin": e_fin, "peso_ini": p_ini,
                      "peso_fin": p_fin, "kg_cerdo": f["kg_cerdo"], "siguiente": f["siguiente"]})
        edad_cursor = e_fin
    return fases


def peso_esperado_por_edad(edad_dias, peso_nac, peso_dest, edad_dest, fases_din):
    if edad_dias <= 0:
        return peso_nac
    if edad_dias <= edad_dest:
        return peso_nac + ((peso_dest - peso_nac) / max(edad_dest, 1)) * edad_dias
    for f in fases_din:
        if edad_dias <= f["edad_fin"]:
            span = max(f["edad_fin"] - f["edad_ini"], 1)
            return f["peso_ini"] + (f["peso_fin"] - f["peso_ini"]) * ((edad_dias - f["edad_ini"]) / span)
    ult = fases_din[-1]
    return ult["peso_fin"] + (edad_dias - ult["edad_fin"]) * 0.85


def fase_por_edad(edad_dias, edad_dest, peso_dest, fases_din):
    if edad_dias < edad_dest:
        return {"fase": "Lactancia", "edad_ini": 0, "edad_fin": edad_dest, "peso_ini": 1.4,
                "peso_fin": peso_dest, "kg_cerdo": 0.0, "siguiente": "Fase 0"}
    for f in fases_din:
        if edad_dias <= f["edad_fin"]:
            return f
    return fases_din[-1]


def evaluar_fase_lote(lote_row, df_cons, hoy_date, edad_dest, peso_dest, fases_din):
    lote_id = str(lote_row["ID_Lote"]).strip()
    cant_ini = int(num(lote_row["Cant_Inicial"]))
    cant_act = int(num(lote_row["Cant_Actual"]))
    f_ini = parse_fecha(lote_row["Fecha_Inicio"])
    edad_ini = int(num(lote_row.get("Edad_Inicial_Dias", 0)))
    dias_t = max((hoy_date - f_ini).days, 0) if f_ini else 0
    edad_act = edad_ini + dias_t

    etapa_reg = str(lote_row.get("Etapa", "")).strip()
    info_edad = fase_por_edad(edad_act, edad_dest, peso_dest, fases_din)
    info_f = next((f for f in fases_din if f["fase"] == etapa_reg), info_edad)

    poblacion = max((cant_ini + cant_act) / 2.0, float(cant_act), 1.0)
    kg_meta = round(info_f["kg_cerdo"] * poblacion, 1)
    kg_cons = 0.0
    if df_cons is not None and not df_cons.empty and info_f["kg_cerdo"] > 0:
        sub = df_cons[mk(df_cons, "ID_Destino", lote_id) & mk(df_cons, "Tipo_Concentrado", info_f["fase"])]
        kg_cons = float(to_num(sub["Kilos_Servidos"]).sum())
    return {
        "edad_actual": edad_act,
        "fase_registrada": info_f["fase"],
        "fase_por_edad": info_edad["fase"],
        "siguiente_fase": info_f["siguiente"],
        "kg_por_cerdo_fase": info_f["kg_cerdo"],
        "kg_meta_lote": kg_meta,
        "kg_consumidos_fase": round(kg_cons, 1),
        "kg_restantes_fase": round(max(kg_meta - kg_cons, 0.0), 1),
        "edad_fin_fase": info_f["edad_fin"],
        "peso_objetivo_fin_fase": info_f["peso_fin"],
    }


# ==============================================================================
# BODEGA: FIFO Y REVERSIÓN CON VALIDACIÓN ESTRICTA
# ==============================================================================
def calcular_fifo_bodega(df_bod, cat, nombre, pres, unidad, cantidad, contenido_unidad=None):
    if df_bod is None or df_bod.empty:
        return 0.0, [], float(cantidad)
    cond = (
        (df_bod["Categoria_Insumo"].astype(str).str.strip() == cat)
        & (df_bod["Nombre_Insumo"].astype(str).str.strip() == nombre)
        & (df_bod["Unidad_Medida"].astype(str).str.strip() == unidad)
        & (to_num(df_bod["Saldo_Disponible"]) > 0)
    )
    if pres is not None:
        cond = cond & (df_bod["Presentacion"].astype(str).str.strip() == pres)
    if contenido_unidad is not None:
        cond = cond & np.isclose(to_num(df_bod["Contenido_Por_Unidad"]), float(contenido_unidad), atol=1e-3)
    sub = df_bod[cond].copy()
    sub["_f"] = pd.to_datetime(sub["Fecha"], errors="coerce")
    sub["_i"] = sub["ID_Compra"].astype(str).str.strip()
    sub = sub.sort_values(["_f", "_i"], kind="stable", na_position="last")
    restante, costo, plan = max(float(cantidad), 0.0), 0.0, []
    for idx, row in sub.iterrows():
        if restante <= 1e-6:
            break
        disp, c_unit = num(row["Saldo_Disponible"]), num(row["Costo_Por_Medida"])
        tomar = min(disp, restante)
        costo += tomar * c_unit
        plan.append({"idx": idx, "id": str(row["ID_Compra"]), "tomado": round(tomar, 4), "nuevo": round(disp - tomar, 4)})
        restante -= tomar
    return round(costo, 2), plan, round(restante, 4)


def aplicar_plan(df_bod, plan):
    for p in plan:
        df_bod.at[p["idx"], "Saldo_Disponible"] = p["nuevo"]


def plan_a_json(plan):
    return [{"id": p["id"], "tomado": p["tomado"]} for p in plan]


def revertir_plan(df_bod, plan_json):
    """Devuelve a bodega lo que un FIFO había descontado. Valida antes de modificar."""
    for p in plan_json:
        if not mk(df_bod, "ID_Compra", p["id"]).any():
            return False
    for p in plan_json:
        m = mk(df_bod, "ID_Compra", p["id"])
        i = df_bod.index[m][0]
        df_bod.at[i, "Saldo_Disponible"] = round(num(df_bod.at[i, "Saldo_Disponible"]) + float(p["tomado"]), 4)
    return True


def cargar_json(txt):
    try:
        return json.loads(txt) if str(txt).strip() else {}
    except Exception:
        return {}


# ==============================================================================
# PLANIFICADOR INTELIGENTE DE BANDAS
# ==============================================================================
def calcular_plan_inteligente_bandas(hembras_df, repro_df, hoy_date, num_bandas, intervalo_dias, cupo_max):
    lista_bandas = [f"Banda {i:02d}" for i in range(1, num_bandas + 1)]
    if hembras_df.empty:
        return pd.DataFrame(), pd.DataFrame(), hoy_date

    info_ciclos = {}
    if not repro_df.empty:
        abiertos = repro_df[repro_df["Estado_Prenez"].astype(str).str.strip().isin(ESTADOS_CICLO_ABIERTO)]
        for _, r in abiertos.iterrows():
            cid = str(r["ID_Cerda"]).strip()
            fp = parse_fecha(r.get("Fecha_Real_Parto", "")) or parse_fecha(r.get("Fecha_Prob_Parto", ""))
            info_ciclos[cid] = {"fecha_parto": fp, "fecha_destete": parse_fecha(r.get("Fecha_Prob_Destete", "")),
                                "id_evento": str(r["ID_Evento"]).strip()}

    con_fecha, vacias = [], []
    for _, h in hembras_df.iterrows():
        cid, est = str(h["ID_Animal"]).strip(), str(h["Estado"]).strip()
        f_cambio = parse_fecha(h.get("Fecha_Ultimo_Cambio_Estado", ""))
        ciclo = info_ciclos.get(cid)
        banda_act = str(h.get("Banda", "")).strip()
        if ciclo and ciclo["fecha_parto"]:
            con_fecha.append({"ID_Cerda": cid, "Estado": est, "Banda_Actual": banda_act,
                              "Fecha_Parto": ciclo["fecha_parto"], "ID_Evento": ciclo["id_evento"]})
        else:
            disp = hoy_date
            if f_cambio and est == "Vacía" and (hoy_date - f_cambio).days < DIAS_CELO_POST_DESTETE:
                disp = f_cambio + timedelta(days=DIAS_CELO_POST_DESTETE)
            vacias.append({"ID_Cerda": cid, "Estado": est, "Banda_Actual": banda_act, "Fecha_Disponible": disp})

    if con_fecha:
        con_fecha.sort(key=lambda x: x["Fecha_Parto"])
        parto_ancla = con_fecha[0]["Fecha_Parto"]
    else:
        parto_ancla = hoy_date + timedelta(days=DIAS_GESTACION)

    ocupacion = {b: [] for b in lista_bandas}
    gest = []
    for it in con_fecha:
        diff = (it["Fecha_Parto"] - parto_ancla).days
        idx_ideal = int(round(diff / max(intervalo_dias, 1))) % num_bandas
        elegida = None
        for off in range(num_bandas):
            for signo in ([0] if off == 0 else [1, -1]):
                cb = lista_bandas[(idx_ideal + signo * off) % num_bandas]
                if len(ocupacion[cb]) < cupo_max:
                    elegida = cb
                    break
            if elegida:
                break
        if elegida:
            ocupacion[elegida].append(it["ID_Cerda"])
        gest.append({
            "ID_Cerda": it["ID_Cerda"], "Estado": it["Estado"],
            "Parto_Estimado_Real": it["Fecha_Parto"].strftime("%Y-%m-%d"),
            "Banda_Anterior": it["Banda_Actual"] or "Sin Asignar",
            "Banda_Sugerida": elegida or "Sin Asignar (Capacidad Llena)",
            "Accion_Recomendada": f"Mantener calendario (Parto {it['Fecha_Parto'].strftime('%d/%m/%Y')})",
            "ID_Evento": it["ID_Evento"],
        })

    ciclo_completo = intervalo_dias * num_bandas
    ins_ancla = parto_ancla - timedelta(days=DIAS_GESTACION)
    while ins_ancla < hoy_date - timedelta(days=ciclo_completo):
        ins_ancla += timedelta(days=ciclo_completo)

    vac = []
    vacias.sort(key=lambda x: x["Fecha_Disponible"])
    for v in vacias:
        mejor_b, mejor_f, menor = None, None, 10 ** 9
        for idx_b, b in enumerate(lista_bandas):
            if len(ocupacion[b]) >= cupo_max:
                continue
            f_ia = ins_ancla + timedelta(days=idx_b * intervalo_dias)
            while f_ia < v["Fecha_Disponible"]:
                f_ia += timedelta(days=ciclo_completo)
            espera = (f_ia - v["Fecha_Disponible"]).days
            if espera < menor:
                menor, mejor_b, mejor_f = espera, b, f_ia
        if mejor_b:
            ocupacion[mejor_b].append(v["ID_Cerda"])
            f_p = mejor_f + timedelta(days=DIAS_GESTACION)
            dias = (mejor_f - hoy_date).days
            cuando = "HOY MISMO" if dias <= 0 else f"en {dias} días ({mejor_f.strftime('%d/%m/%Y')})"
            vac.append({"ID_Cerda": v["ID_Cerda"], "Estado": v["Estado"],
                        "Parto_Estimado_Real": f"Proy. {f_p.strftime('%Y-%m-%d')}",
                        "Banda_Anterior": v["Banda_Actual"] or "Sin Asignar", "Banda_Sugerida": mejor_b,
                        "Accion_Recomendada": f"Inseminar {cuando} → Parto {f_p.strftime('%d/%m/%Y')}", "ID_Evento": ""})
        else:
            vac.append({"ID_Cerda": v["ID_Cerda"], "Estado": v["Estado"], "Parto_Estimado_Real": "—",
                        "Banda_Anterior": v["Banda_Actual"] or "Sin Asignar",
                        "Banda_Sugerida": "Sin Asignar (Capacidad Llena)",
                        "Accion_Recomendada": "Ampliar cupo por banda o número de bandas en Configuración", "ID_Evento": ""})

    resumen = pd.DataFrame([{
        "Banda": b, "Cerdas Asignadas en Plan": len(ocupacion[b]), "Cupo Máximo": cupo_max,
        "Cupos Libres": max(cupo_max - len(ocupacion[b]), 0),
        "Cerdas": ", ".join(ocupacion[b]) if ocupacion[b] else "—",
    } for b in lista_bandas])
    return pd.DataFrame(gest + vac), resumen, ins_ancla


# ==============================================================================
# CONTROL DE ACCESO
# ==============================================================================
for _k, _v in {"autenticado": False, "rol_usuario": None, "usuario": "", "intentos": 0, "bloqueo_hasta": 0.0}.items():
    st.session_state.setdefault(_k, _v)

ADMIN_PASS = secreto("admin_password")
OPERARIO_PIN = secreto("operario_pin")


def _iguales(a, b):
    return hmac.compare_digest(str(a).encode("utf-8"), str(b).encode("utf-8"))


if not st.session_state["autenticado"]:
    _c1, _c2, _c3 = st.columns([1, 1.4, 1])
    with _c2:
        st.markdown('<div style="font-size: 110px; line-height: 1.05;">🐽</div>', unsafe_allow_html=True)
        st.markdown('<div class="main-header">PorciGestión Pro v4.1</div>', unsafe_allow_html=True)
        st.markdown('<div class="sub-header">Sistema Integral de Administración y Analítica Porcina</div>', unsafe_allow_html=True)

        bloqueado = time.time() < st.session_state["bloqueo_hasta"]
        if bloqueado:
            st.warning(f"⏳ Demasiados intentos. Espera {int(st.session_state['bloqueo_hasta'] - time.time()) + 1} s.")

        perfil_sel = st.selectbox("Perfil de ingreso:", ["Operario de Granja (Trabajador)", "Administrador (Gerencia)"])
        with st.form("form_login"):
            nombre = st.text_input("Tu nombre (queda registrado en cada operación):", max_chars=40)
            clave = ""
            if perfil_sel.startswith("Administrador"):
                clave = st.text_input("Contraseña de Administrador:", type="password")
            elif OPERARIO_PIN:
                clave = st.text_input("PIN de la granja:", type="password")
            enviar = st.form_submit_button("Ingresar", type="primary", use_container_width=True, disabled=bloqueado)

        if enviar:
            nombre = nombre.strip()
            ok, msg = False, ""
            if len(nombre) < 2:
                msg = "Escribe tu nombre."
            elif perfil_sel.startswith("Administrador"):
                if not ADMIN_PASS:
                    msg = "El perfil administrador no está configurado. Define `admin_password` en los Secrets."
                else:
                    ok = _iguales(clave, ADMIN_PASS)
                    msg = "" if ok else "❌ Contraseña incorrecta."
            else:
                ok = (not OPERARIO_PIN) or _iguales(clave, OPERARIO_PIN)
                msg = "" if ok else "❌ PIN incorrecto."
            if ok:
                st.session_state.update(autenticado=True, usuario=nombre, intentos=0,
                                        rol_usuario="admin" if perfil_sel.startswith("Administrador") else "operario")
                st.rerun()
            else:
                if len(nombre) >= 2:
                    st.session_state["intentos"] += 1
                    if st.session_state["intentos"] >= 5:
                        st.session_state["bloqueo_hasta"] = time.time() + 60
                        st.session_state["intentos"] = 0
                st.error(msg)
    st.stop()

es_admin = st.session_state["rol_usuario"] == "admin"

# ==============================================================================
# ==============================================================================
# CARGA DE DATOS
# ==============================================================================
with st.sidebar:
    st.markdown('<div style="font-size: 80px; line-height: 1.05;">🐽</div>', unsafe_allow_html=True)
    st.title("PorciGestión Pro v4.1")
    if es_admin:
        st.success(f"👑 Administrador: **{usuario_actual()}**")
    else:
        st.info(f"👷 Operario: **{usuario_actual()}**")
    if st.button("🚪 Cerrar sesión", use_container_width=True):
        for _k in ("autenticado", "rol_usuario", "usuario"):
            st.session_state[_k] = False if _k == "autenticado" else None
        st.rerun()
    if st.button("🔄 Sincronizar con Google Sheets", use_container_width=True):
        st.cache_data.clear()
        st.rerun()
    st.caption(f"📅 {hoy.strftime('%d/%m/%Y')} (hora Colombia {ahora().strftime('%H:%M')})")
    st.divider()

datos, _hashes, _errores = cargar_datos_seguros()
if _errores:
    st.session_state["lectura_corrupta"] = True
    st.error("🚨 **ERROR DE CONEXIÓN TEMPORAL CON GOOGLE SHEETS**")
    st.warning("Por seguridad, el guardado está bloqueado hasta restablecer la lectura. "
               "Si ves el código `429`, espera 60 segundos y pulsa Reintentar una sola vez.")
    for _e in _errores:
        st.code(_e)
    if st.button("🔄 Reintentar conexión"):
        st.cache_data.clear()
        st.session_state["lectura_corrupta"] = False
        st.rerun()
    st.stop()
st.session_state["lectura_corrupta"] = False
st.session_state["hashes_carga"] = _hashes

df_rep = datos["Reproductores"]
df_repro = datos["Reproduccion"]
df_lotes = datos["Lotes_Engorde"]
df_bodega = datos["Bodega"]
df_consumo = datos["Consumo_Alimento"]
df_sanidad = datos["Sanidad_Eventos"]
df_ventas = datos["Ventas"]
df_inv = datos["Inversiones_Gastos"]
df_pes = datos["Pesajes"]
df_aud = datos["Auditoria"]
df_cfg = datos["Configuracion"] if not datos["Configuracion"].empty else CONFIG_DEFAULT.copy()

consumo_v = vigentes(df_consumo)
sanidad_v = vigentes(df_sanidad)
ventas_v = vigentes(df_ventas)

# Parámetros globales
PESO_META = get_config(df_cfg, "Peso_Meta_Kg", 120.0)
EDAD_DESTETE = int(get_config(df_cfg, "Edad_Destete_Dias", 21))
PESO_NAC = get_config(df_cfg, "Peso_Nacimiento_Prom_Kg", 1.4)
PESO_DEST_21D = get_config(df_cfg, "Peso_Destete_21d_Kg", 6.2)
PROGRAMA_FASES = construir_programa_fases(EDAD_DESTETE, PESO_DEST_21D, PESO_META)
EDAD_META = PROGRAMA_FASES[-1]["edad_fin"]
MARGEN_CUIDO_DEFAULT = get_config(df_cfg, "Margen_Venta_Cuido_Pct", 18.0)
META_CERDOS_MES = int(get_config(df_cfg, "Meta_Cerdos_Mes", 40))
META_INTERMEDIA_MES = int(get_config(df_cfg, "Meta_Intermedia_Cerdos_Mes", 20))
META_UTIL_CERDO = float(get_config(df_cfg, "Meta_Utilidad_Por_Cerdo", 200000.0))
INTERVALO_BANDAS = int(get_config(df_cfg, "Intervalo_Bandas_Dias", 15))
NUM_BANDAS = int(get_config(df_cfg, "Numero_Bandas", 10))
CUPO_BANDA = int(get_config(df_cfg, "Cupo_Max_Cerdas_Banda", 2))
MAX_DIAS_ABIERTOS = int(get_config(df_cfg, "Alerta_Dias_Abiertos", 7))
STOCK_MIN_CONC = float(get_config(df_cfg, "Stock_Min_Concentrado_Kg", 120))
STOCK_MIN_BOT = float(get_config(df_cfg, "Stock_Min_Botiquin_Presentaciones", 1))
RESERVA_CAPITAL = float(get_config(df_cfg, "Reserva_Capital_Trabajo", 4500000))
COSTO_IA_DEFAULT = float(get_config(df_cfg, "Costo_Servicio_IA_Default", 45000))

with st.sidebar:
    if es_admin:
        opciones_menu = [
            "🚨 Tablero de Alertas", "🔮 Simulador y Proyección a Metas", "💼 Salud Financiera y Reinversión",
            "📅 Escalonamiento y Bandas", "🧬 Reproducción (IA y Partos)", "🐖 Lotes, Curva y Fases",
            "🌾 Bodega, Arqueo y Botiquín", "💉 Sanidad y Mortalidad", "💰 Ventas (Marranos / Cuido)",
            "📊 Analítica, Metas y Reportes", "⚙️ Gestionar Cerdas y Metas", "🛠️ Correcciones, Respaldo y Auditoría",
        ]
    else:
        opciones_menu = ["🚨 Tablero de Alertas", "🧬 Reproducción (IA y Partos)", "🐖 Lotes, Curva y Fases",
                         "🌾 Bodega, Arqueo y Botiquín", "💉 Sanidad y Mortalidad"]
    menu = st.radio("Módulos del Sistema", opciones_menu)

mostrar_flash()

# ==============================================================================
# FILTROS DE ESTADO ANIMAL Y ALERTAS
# ==============================================================================
reproductores_activos_df = df_rep[~df_rep["Estado"].astype(str).str.strip().isin(ESTADOS_INACTIVOS_REP)].copy()
hembras_activas_df = reproductores_activos_df[reproductores_activos_df["Tipo"].astype(str).str.contains("Hembra", na=False)].copy()
verracos_activos_df = reproductores_activos_df[reproductores_activos_df["Tipo"].astype(str).str.contains("Verraco", na=False)].copy()
madres_activas_tot = len(hembras_activas_df)

eventos_abiertos_df = df_repro[df_repro["Estado_Prenez"].astype(str).str.strip().isin(ESTADOS_CICLO_ABIERTO)].copy()
cerdas_con_ciclo_abierto = set(opciones_limpias(eventos_abiertos_df["ID_Cerda"]))

lotes_activos = df_lotes[(df_lotes["Estado"].astype(str).str.strip() == "Activo")].copy()

alertas_criticas, alertas_preventivas = [], []

ids_hembras_activas = set(opciones_limpias(hembras_activas_df["ID_Animal"]))
for _, r in eventos_abiertos_df.iterrows():
    cerda = str(r["ID_Cerda"]).strip()
    if cerda not in ids_hembras_activas:
        continue
    est = str(r["Estado_Prenez"]).strip()
    f_parto, f_eco, f_dest = parse_fecha(r["Fecha_Prob_Parto"]), parse_fecha(r["Fecha_Eco_28d"]), parse_fecha(r["Fecha_Prob_Destete"])
    if est == "Preñada" and f_parto:
        dias_p = (f_parto - hoy).days
        if dias_p < 0:
            alertas_criticas.append(f"🚨 **Parto Atrasado ({cerda} - {r.get('Banda','')}):** Fecha probable `{f_parto}` (**{abs(dias_p)} días de atraso**). Revisar urgente.")
        elif dias_p <= 5:
            alertas_criticas.append(f"🔴 **Parto Próximo ({cerda} - {r.get('Banda','')}):** Programado `{f_parto}` (en {dias_p} días). Preparar maternidad.")
    if est == "Pendiente Eco" and f_eco and hoy >= f_eco:
        alertas_preventivas.append(f"🔵 **Confirmar Preñez ({cerda}):** Cumplió 28 días (`{f_eco}`). Realizar ecografía o chequeo de retorno.")
    if est == "En Lactancia" and f_dest and (hoy - f_dest).days >= -2:
        alertas_preventivas.append(f"🍼 **Destete Listo ({cerda} / Lote {r.get('Nombre_Lote_Asignado','')}):** Fecha objetivo `{f_dest}`.")

for _, h in hembras_activas_df[hembras_activas_df["Estado"].astype(str).str.strip() == "Vacía"].iterrows():
    f_cambio = parse_fecha(h.get("Fecha_Ultimo_Cambio_Estado", ""))
    if f_cambio and (hoy - f_cambio).days > MAX_DIAS_ABIERTOS:
        alertas_criticas.append(f"⏳ **Días Abiertos ({h['ID_Animal']} - {h.get('Banda','')}):** **{(hoy - f_cambio).days} días vacía** (límite {MAX_DIAS_ABIERTOS}).")

for _, l in lotes_activos.iterrows():
    ev_f = evaluar_fase_lote(l, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
    edad_actual = ev_f["edad_actual"]
    peso_act = num(l["Peso_Prom_Actual_Kg"])
    peso_esp = peso_esperado_por_edad(edad_actual, PESO_NAC, PESO_DEST_21D, EDAD_DESTETE, PROGRAMA_FASES)
    if ev_f["kg_meta_lote"] > 0:
        if ev_f["kg_consumidos_fase"] >= ev_f["kg_meta_lote"]:
            alertas_criticas.append(f"🌾 **Cambio de Fase ({l['ID_Lote']}):** completó **{ev_f['kg_consumidos_fase']:.1f}/{ev_f['kg_meta_lote']:.1f} kg de {ev_f['fase_registrada']}**. Pasar a **{ev_f['siguiente_fase']}**.")
        elif ev_f["kg_consumidos_fase"] >= ev_f["kg_meta_lote"] * 0.88:
            alertas_preventivas.append(f"📦 **Próximo Cambio de Fase ({l['ID_Lote']}):** {ev_f['kg_consumidos_fase']:.1f}/{ev_f['kg_meta_lote']:.1f} kg de {ev_f['fase_registrada']} (faltan **{ev_f['kg_restantes_fase']:.1f} kg**).")
        elif edad_actual > ev_f["edad_fin_fase"]:
            alertas_preventivas.append(f"⏰ **Desfase Edad vs Etapa ({l['ID_Lote']}):** {edad_actual} días (corresponde a **{ev_f['fase_por_edad']}**) pero está en **{ev_f['fase_registrada']}**.")
    if edad_actual >= EDAD_DESTETE + 7 and (peso_act - peso_esp) < -3.5:
        alertas_preventivas.append(f"📉 **Bajo Crecimiento ({l['ID_Lote']}):** {peso_act:.1f} kg a los {edad_actual} d vs {peso_esp:.1f} kg esperados ({peso_act - peso_esp:+.1f}).")

for _, s in sanidad_v.iterrows():
    f_ret = parse_fecha(s.get("Fecha_Fin_Retiro", ""))
    if f_ret and f_ret >= hoy:
        alertas_criticas.append(f"🚫 **Retiro Vigente ({s['ID_Destino']}):** `{s['Medicamento']}` hasta `{f_ret}`.")

if not df_bodega.empty:
    _b = df_bodega.copy()
    _b["Saldo_Num"] = to_num(_b["Saldo_Disponible"])
    _b["Cont_Num"] = to_num(_b["Contenido_Por_Unidad"]).replace(0, 1)
    _res = _b.groupby(["Categoria_Insumo", "Nombre_Insumo", "Unidad_Medida"], as_index=False).agg(Saldo=("Saldo_Num", "sum"), Cont=("Cont_Num", "max"))
    for _, r in _res.iterrows():
        if r["Categoria_Insumo"] == "Concentrado":
            if r["Saldo"] < STOCK_MIN_CONC:
                alertas_preventivas.append(f"🌾 **Stock Bajo Concentrado ({r['Nombre_Insumo']}):** quedan **{r['Saldo']:.1f} kg** ({r['Saldo']/max(r['Cont'],1):.1f} bultos).")
        elif r["Saldo"] / max(r["Cont"], 1) < STOCK_MIN_BOT:
            alertas_preventivas.append(f"💊 **Botiquín Bajo ({r['Nombre_Insumo']}):** quedan **{r['Saldo']:.1f} {r['Unidad_Medida']}** ({r['Saldo']/max(r['Cont'],1):.1f} presentaciones).")

cerdos_vendidos_30d, utilidad_prom_por_cerdo_hist, costo_prod_prom_cerdo_hist = 0, 0.0, 0.0
_vc = ventas_v[ventas_v["Linea_Negocio"].astype(str).str.contains("Cebados", na=False)]
if not _vc.empty:
    _n = float(to_num(_vc["Cantidad_Animales_O_Unidades"]).sum())
    utilidad_prom_por_cerdo_hist = float(to_num(_vc["Utilidad_Neta"]).sum()) / max(_n, 1.0)
    costo_prod_prom_cerdo_hist = float(to_num(_vc["Costo_Produccion_Asignado"]).sum()) / max(_n, 1.0)
    for _, vc in _vc.iterrows():
        fv = parse_fecha(vc["Fecha"])
        if fv and 0 <= (hoy - fv).days <= 30:
            cerdos_vendidos_30d += int(num(vc["Cantidad_Animales_O_Unidades"]))

# ==============================================================================
# MÓDULO 1: TABLERO DE ALERTAS
# ==============================================================================
if menu == "🚨 Tablero de Alertas":
    st.markdown('<div class="main-header">🚨 Centro de Control y Alertas Operativas</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="sub-header">Fecha: <b>{hoy.strftime("%d/%m/%Y")}</b> | Escalón 1: <b>{META_INTERMEDIA_MES} cerdos/mes</b> → Meta Final: <b>{META_CERDOS_MES} cerdos/mes</b></div>', unsafe_allow_html=True)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("🐷 Cerdas Madres Activas", madres_activas_tot)
    c2.metric("🐖 Cerdos en Crecimiento", int(to_num(lotes_activos["Cant_Actual"]).sum()) if not lotes_activos.empty else 0)
    if es_admin:
        c3.metric("🎯 Ventas (0–30d) vs Escalón 1", f"{cerdos_vendidos_30d} / {META_INTERMEDIA_MES}", delta=f"Meta final: {META_CERDOS_MES}/mes")
    else:
        c3.metric("🌾 Lotes Activos", len(lotes_activos))
    c4.metric("🔔 Alertas", len(alertas_criticas) + len(alertas_preventivas))
    st.divider()
    ca, cb = st.columns(2)
    with ca:
        st.subheader("🔴 Alertas Críticas (Acción Inmediata)")
        for a in alertas_criticas:
            st.error(a)
        if not alertas_criticas:
            st.success("✅ No hay alertas críticas.")
    with cb:
        st.subheader("🟡 Alertas Preventivas y Nutricionales")
        for a in alertas_preventivas:
            st.warning(a)
        if not alertas_preventivas:
            st.info("✅ Todo dentro de meta.")

# ==============================================================================
# MÓDULO 2: SIMULADOR (SOLO ADMIN)
# ==============================================================================
elif menu == "🔮 Simulador y Proyección a Metas":
    st.markdown('<div class="main-header">🔮 Simulador de Crecimiento y Diagnóstico</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Proyección con rezago de 9 meses para madres incorporadas (gestación + ceba). Es una referencia: ajusta los supuestos a tu realidad.</div>', unsafe_allow_html=True)

    _opex = df_inv[df_inv["Tipo_Movimiento"].astype(str).str.strip() == "Gasto Fijo Operativo"].copy()
    _gasto_real = 0.0
    if not _opex.empty:
        _opex["_f"] = pd.to_datetime(_opex["Fecha"], errors="coerce")
        _meses = max(_opex["_f"].dt.to_period("M").nunique(), 1)
        _gasto_real = float(to_num(_opex["Monto"]).sum()) / _meses

    col_m1, col_m2, col_m3 = st.columns([1.2, 1, 1])
    modo_meta = col_m1.selectbox("🎯 Objetivo:", [f"Primer Escalón ({META_INTERMEDIA_MES} cerdos/mes)", f"Meta Final ({META_CERDOS_MES} cerdos/mes)", "Meta Personalizada"])
    default_obj = META_INTERMEDIA_MES if "Primer" in modo_meta else (META_CERDOS_MES if "Final" in modo_meta else 20)
    objetivo = col_m2.number_input("Cerdos Vendidos / Mes Objetivo", min_value=2, max_value=100, value=int(min(max(default_obj, 2), 100)), step=2)
    obj_util = col_m3.number_input("Utilidad Neta Meta / Cerdo ($)", min_value=50000.0, max_value=500000.0, value=float(min(max(META_UTIL_CERDO, 50000.0), 500000.0)), step=10000.0)

    with st.expander("⚙️ Supuestos del simulador (editables)", expanded=False):
        a1, a2, a3, a4 = st.columns(4)
        COSTO_CERDA = a1.number_input("Costo cerda lista ($)", min_value=0.0, value=1800000.0, step=50000.0)
        COSTO_RETENIDA = a2.number_input("Costo retener primeriza propia ($)", min_value=0.0, value=650000.0, step=50000.0)
        cerdos_mes_madre = a3.number_input("Cerdos vendidos / madre / mes", min_value=0.5, max_value=4.0, value=2.25, step=0.05)
        util_bulto = a4.number_input("Utilidad por bulto de cuido ($)", min_value=0.0, value=13500.0, step=500.0)
        g1, g2 = st.columns(2)
        gasto_base = g1.number_input("Gasto fijo mensual (≤22 cerdos) ($)", min_value=0.0, value=float(round(_gasto_real)) if _gasto_real > 0 else 2200000.0, step=100000.0)
        gasto_alto = g2.number_input("Gasto fijo mensual (>22 cerdos) ($)", min_value=0.0, value=float(round(_gasto_real * 1.5)) if _gasto_real > 0 else 3400000.0, step=100000.0)
        if _gasto_real > 0:
            st.caption(f"Gasto fijo real promedio registrado: ${_gasto_real:,.0f}/mes.")

    st.divider()
    s1, s2, s3 = st.columns(3)
    madres_base = s1.number_input("Cerdas Madres Activas Hoy", min_value=1, max_value=50, value=int(min(max(madres_activas_tot, 2), 50)), step=1)
    estrategia = s2.selectbox("Estrategia de Pie de Cría", ["Acelerada: Comprar cerdas listas", "Mixta: Compra inicial + retención de primerizas propias", "Orgánica: Solo retener primerizas propias (sin compra)"])
    comprar_ya = s3.slider("Cerdas listas a comprar en Mes 1", 0, 20, 4 if "Acelerada" in estrategia else (2 if "Mixta" in estrategia else 0))
    s4, s5, s6 = st.columns(3)
    ajuste_cuido = s4.slider("Variación Costo Concentrado (%)", -15, 15, 0)
    bultos_ext = s5.slider("Venta Cuido a Terceros (bultos/mes)", 0, 150, 25, step=5)
    aporte = s6.number_input("Aporte Capital Extra Socio ($)", min_value=0.0, max_value=150000000.0, value=0.0, step=2000000.0)

    madres_nec = int(np.ceil(objetivo / cerdos_mes_madre))
    madres_falt = max(madres_nec - madres_base, 0)
    costo_base = costo_prod_prom_cerdo_hist if costo_prod_prom_cerdo_hist > 0 else 720000.0
    util_base = utilidad_prom_por_cerdo_hist if utilidad_prom_por_cerdo_hist > 0 else 280000.0
    util_cerdo_sim = util_base + (costo_base * 0.65) * (-ajuste_cuido / 100.0)

    filas, madres_m = [], float(madres_base)
    caja = float(aporte) - comprar_ya * COSTO_CERDA
    caja_min, mes_logro, hist = caja, None, [float(madres_base)]
    for mes in range(0, 25):
        egreso = 0.0
        if mes == 1 and comprar_ya > 0:
            madres_m = min(madres_m + comprar_ya, madres_nec)
            egreso = comprar_ya * COSTO_CERDA
        elif mes >= 2 and madres_m < madres_nec:
            if "Acelerada" in estrategia:
                if mes % 2 == 0 and caja >= COSTO_CERDA + 2500000:
                    madres_m += 1; caja -= COSTO_CERDA; egreso = COSTO_CERDA
            elif "Mixta" in estrategia:
                if mes >= 7 and mes % 2 == 1 and caja >= 1500000:
                    madres_m += 1; caja -= COSTO_RETENIDA; egreso = COSTO_RETENIDA
            else:
                if mes >= 7 and hist[mes - 7] >= 2 and caja >= 1500000:
                    madres_m += 1; caja -= COSTO_RETENIDA; egreso = COSTO_RETENIDA
        hist.append(madres_m)
        vendidos = int(round(hist[max(0, mes - 9)] * cerdos_mes_madre))
        if vendidos >= objetivo and mes_logro is None:
            mes_logro = mes
        flujo = vendidos * util_cerdo_sim + bultos_ext * util_bulto - (gasto_base if vendidos <= 22 else gasto_alto)
        caja += flujo
        caja_min = min(caja_min, caja)
        filas.append({"Mes": f"Mes {mes:02d}", "Madres Activas": int(madres_m), "Cerdos Vendidos / Mes": vendidos, "Meta Objetivo": objetivo,
                      "Inversión Reemplazos ($)": round(egreso), "Flujo Operativo Mensual ($)": round(flujo), "Caja Acumulada ($)": round(caja)})
    df_sim = pd.DataFrame(filas)

    st.divider()
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("⏱️ Tiempo a Meta", f"En {mes_logro} meses" if mes_logro is not None else "> 24 meses", delta=f"Meta: {objetivo} cerdos/mes")
    k2.metric("🐷 Madres Necesarias", f"{madres_nec}", delta=f"{madres_falt:+d} vs base ({madres_base})")
    k3.metric("💵 Utilidad / Cerdo Simulada", f"${util_cerdo_sim:,.0f}", delta=f"{util_cerdo_sim - obj_util:+,.0f} vs meta")
    k4.metric("🏦 Punto Mínimo de Caja", f"${caja_min:,.0f}", delta="Deficitario" if caja_min < 0 else "Caja positiva")

    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df_sim["Mes"], y=df_sim["Cerdos Vendidos / Mes"], mode="lines+markers", name="Cerdos Vendidos / Mes", line=dict(color="#1E8449", width=3)))
    fig.add_trace(go.Scatter(x=df_sim["Mes"], y=df_sim["Meta Objetivo"], mode="lines", name="Meta", line=dict(color="#D35400", width=2, dash="dash")))
    fig.update_layout(title=f"Curva hacia {objetivo} cerdos/mes (24 meses)", yaxis_title="Cerdos / Mes", height=380)
    st.plotly_chart(fig, use_container_width=True)
    if caja_min < 0:
        st.error(f"🚨 **Déficit de caja (${abs(caja_min):,.0f}).** Se sugiere un aporte de al menos **${abs(caja_min) + 2000000:,.0f}** o reducir la compra inicial de madres.")
    else:
        st.success("✅ La caja se mantiene positiva durante toda la proyección.")
    with st.expander("📋 Tabla mes a mes"):
        st.dataframe(df_sim, use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 3: SALUD FINANCIERA (SOLO ADMIN)
# ==============================================================================
elif menu == "💼 Salud Financiera y Reinversión":
    st.markdown('<div class="main-header">💼 Salud Financiera y Flujo de Caja Registrado</div>', unsafe_allow_html=True)

    lineas = {"marranos": [0.0, 0.0], "descarte": [0.0, 0.0], "cuido": [0.0, 0.0], "otros": [0.0, 0.0]}
    ingresos_brutos, fletes = 0.0, 0.0
    for _, v in ventas_v.iterrows():
        linea = str(v.get("Linea_Negocio", ""))
        ib, un = num(v["Ingreso_Bruto"]), num(v["Utilidad_Neta"])
        ingresos_brutos += ib
        fletes += num(v["Costo_Sacrificio_O_Flete"])
        clave = "cuido" if ("Concentrado" in linea or "Cuido" in linea) else "descarte" if "Descarte" in linea else "marranos" if "Cebados" in linea else "otros"
        lineas[clave][0] += ib
        lineas[clave][1] += un
    util_bruta = sum(x[1] for x in lineas.values())

    tipos = df_inv["Tipo_Movimiento"].astype(str).str.strip()
    montos = to_num(df_inv["Monto"])
    suma_t = lambda t: float(montos[tipos == t].sum())
    aportes = suma_t("Aporte de Capital (Socio)")
    creditos = suma_t("Ingreso por Crédito / Préstamo")
    capex = suma_t("Inversión Infraestructura / Activos")
    gastos_fijos = suma_t("Gasto Fijo Operativo")
    retiros = suma_t("Retiro de Utilidades (Ganancia Socio)")
    reinversion = suma_t("Reinversión en Inventario / Operaciones")
    pago_credito = suma_t("Pago de Crédito / Cuota")

    compras_bodega = float((to_num(df_bodega["Unidades_Compradas"]) * to_num(df_bodega["Precio_Unitario"])).sum())
    servicios_ia = float(to_num(df_repro["Costo_Servicio"]).sum())
    sanidad_externa = float(to_num(sanidad_v[sanidad_v["Unidad_Medida"].astype(str).str.strip() == ""]["Costo"]).sum())
    valor_inventario = float((to_num(df_bodega["Saldo_Disponible"]) * to_num(df_bodega["Costo_Por_Medida"])).sum())

    entradas = aportes + creditos + ingresos_brutos
    salidas = capex + compras_bodega + servicios_ia + sanidad_externa + fletes + gastos_fijos + retiros + reinversion + pago_credito
    caja = entradas - salidas
    utilidad_contable = util_bruta - gastos_fijos
    cerdos_v = float(to_num(ventas_v[ventas_v["Linea_Negocio"].astype(str).str.contains("Cebados", na=False)]["Cantidad_Animales_O_Unidades"]).sum())
    util_integral = utilidad_contable / cerdos_v if cerdos_v > 0 else 0.0

    st.subheader("💵 Flujo de Caja Registrado vs. Rentabilidad")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("🏦 Caja Registrada Estimada", f"${caja:,.0f}", delta="Según movimientos registrados")
    k2.metric("📦 Valor Inventario Bodega", f"${valor_inventario:,.0f}")
    k3.metric("📈 Utilidad Contable Neta", f"${utilidad_contable:,.0f}", delta=f"OPEX: ${gastos_fijos:,.0f}")
    k4.metric("🐖 Utilidad Integral / Cerdo", f"${util_integral:,.0f}", delta=f"Margen lote: ${utilidad_prom_por_cerdo_hist:,.0f}")
    st.caption("La caja es una estimación basada SOLO en lo registrado en la app; contrástala con el banco/efectivo real.")

    if caja < RESERVA_CAPITAL:
        st.error(f"🔴 **PRIORIDAD LIQUIDEZ (NO RETIRAR UTILIDADES):** caja estimada **${caja:,.0f}** < colchón mínimo **${RESERVA_CAPITAL:,.0f}**.")
    elif utilidad_contable < capex:
        st.warning(f"🟡 **AMORTIZANDO INVERSIÓN:** liquidez OK (**${caja:,.0f}**), pero la utilidad acumulada (**${utilidad_contable:,.0f}**) aún no cubre el CAPEX (**${capex:,.0f}**).")
    else:
        st.success(f"🟢 **ESTABILIDAD FINANCIERA:** excedente distribuible estimado **${max(caja - RESERVA_CAPITAL, 0):,.0f}**.")

    st.divider()
    st.dataframe(pd.DataFrame([
        {"Línea de Ingreso": "🐖 Venta Cerdos Cebados", "Ingresos Brutos ($)": lineas["marranos"][0], "Margen Bruto ($)": lineas["marranos"][1]},
        {"Línea de Ingreso": "🐷 Venta Cerdas Descarte", "Ingresos Brutos ($)": lineas["descarte"][0], "Margen Bruto ($)": lineas["descarte"][1]},
        {"Línea de Ingreso": "🌾 Distribución Cuido", "Ingresos Brutos ($)": lineas["cuido"][0], "Margen Bruto ($)": lineas["cuido"][1]},
        {"Línea de Ingreso": "🍼 Lechones / Otros", "Ingresos Brutos ($)": lineas["otros"][0], "Margen Bruto ($)": lineas["otros"][1]},
    ]), use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("📝 Registrar Movimiento de Capital, Gasto Fijo o Retiro")
    TIPOS_MOV = ["Gasto Fijo Operativo", "Inversión Infraestructura / Activos", "Reinversión en Inventario / Operaciones",
                 "Retiro de Utilidades (Ganancia Socio)", "Aporte de Capital (Socio)", "Ingreso por Crédito / Préstamo", "Pago de Crédito / Cuota"]
    c1, c2 = st.columns(2)
    tipo_mov = c1.selectbox("Tipo de Movimiento", TIPOS_MOV)
    origen_f = c2.selectbox("Origen de los Fondos", ["Caja Operativa Granja", "Aporte Directo Socio / Capital Propio", "Crédito / Externo"])
    cat_mov = c1.text_input("Categoría", value="Nómina / Mano de Obra" if "Gasto" in tipo_mov else "Movimiento General")
    monto_mov = c2.number_input("Monto ($)", min_value=0.0, value=0.0, step=50000.0)
    desc_mov = c1.text_input("Descripción", placeholder="Ej: Pago nómina operario")
    resp_mov = c2.text_input("Responsable", value=usuario_actual())
    f_mov = c1.date_input("Fecha del movimiento", value=hoy, max_value=hoy)
    obs_mov = st.text_input("Observaciones", value="")
    if st.button("💾 Guardar Movimiento Financiero"):
        if monto_mov <= 0:
            st.error("El monto debe ser mayor que cero.")
        else:
            nid = generar_siguiente_id(df_inv, "ID_Movimiento", "FIN")
            df_inv = pd.concat([df_inv, pd.DataFrame([{
                "ID_Movimiento": nid, "Fecha": f_mov.strftime("%Y-%m-%d"), "Tipo_Movimiento": tipo_mov, "Origen_Fondos": origen_f,
                "Categoria": cat_mov, "Descripcion": desc_mov, "Monto": monto_mov, "Responsable": resp_mov, "Observaciones": obs_mov}])], ignore_index=True)
            guardar_hoja("Inversiones_Gastos", df_inv, "Movimiento financiero", f"{nid} {tipo_mov} ${monto_mov:,.0f}")
            flash(f"Movimiento {nid} registrado.")
            st.rerun()
    st.dataframe(df_inv, use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 4: ESCALONAMIENTO Y BANDAS (SOLO ADMIN)
# ==============================================================================
elif menu == "📅 Escalonamiento y Bandas":
    st.markdown('<div class="main-header">📅 Planificador de Escalonamiento por Bandas</div>', unsafe_allow_html=True)
    ciclo_bio = DIAS_GESTACION + EDAD_DESTETE + DIAS_CELO_POST_DESTETE
    ciclo_bandas = NUM_BANDAS * INTERVALO_BANDAS
    capacidad = NUM_BANDAS * CUPO_BANDA
    st.info(f"📐 Ciclo cerda = **{ciclo_bio} días** ({DIAS_GESTACION} gest + {EDAD_DESTETE} lact + {DIAS_CELO_POST_DESTETE} celo) | {NUM_BANDAS} bandas cada {INTERVALO_BANDAS} d = **{ciclo_bandas} días** (margen **{ciclo_bandas - ciclo_bio:+d} d**). Capacidad instalada: **{capacidad} madres**.")
    if madres_activas_tot > capacidad:
        st.warning(f"⚠️ **{madres_activas_tot} madres activas** superan la capacidad de **{capacidad}** cupos.")

    lista_bandas = [f"Banda {i:02d}" for i in range(1, NUM_BANDAS + 1)]
    df_plan, df_res_plan, fecha_ancla = calcular_plan_inteligente_bandas(hembras_activas_df, df_repro, hoy, NUM_BANDAS, INTERVALO_BANDAS, CUPO_BANDA)
    tab1, tab2, tab3 = st.tabs(["🧠 Asignación Inteligente", "📊 Distribución Actual", "🗓️ Cronograma Maestro"])

    with tab1:
        st.caption(f"Agrupa primero a las cerdas preñadas/lactantes por su fecha real de parto (ventanas de {INTERVALO_BANDAS} días) y calcula cuándo inseminar a cada cerda vacía.")
        if hembras_activas_df.empty:
            st.info("Agrega tus cerdas en 'Gestionar Cerdas y Metas'.")
        else:
            st.dataframe(df_plan[["ID_Cerda", "Estado", "Parto_Estimado_Real", "Banda_Anterior", "Banda_Sugerida", "Accion_Recomendada"]], use_container_width=True, hide_index=True)
            cb1, cb2 = st.columns([1.2, 1])
            with cb1:
                conf_plan = st.checkbox("Confirmo reasignar las bandas de TODAS las cerdas según este plan")
                if st.button("✅ Aplicar Plan de Bandas", type="primary", use_container_width=True, disabled=not conf_plan):
                    cambios_repro = False
                    for _, rp in df_plan.iterrows():
                        b_nueva = "Sin Asignar" if "Capacidad Llena" in rp["Banda_Sugerida"] else rp["Banda_Sugerida"]
                        poner(df_rep, "ID_Animal", rp["ID_Cerda"], Banda=b_nueva)
                        if rp["ID_Evento"]:
                            poner(df_repro, "ID_Evento", rp["ID_Evento"], Banda=b_nueva)
                            cambios_repro = True
                    pares = [("Reproductores", df_rep)] + ([("Reproduccion", df_repro)] if cambios_repro else [])
                    guardar_hojas_seguro(pares, "Aplicar plan de bandas", f"{len(df_plan)} cerdas")
                    flash("Bandas reorganizadas según fechas reales de parto.")
                    st.rerun()
            with cb2:
                with st.expander("✏️ Ajuste Manual Individual"):
                    ids_h = opciones_limpias(hembras_activas_df["ID_Animal"])
                    cerda_sel = st.selectbox("Cerda", ids_h)
                    banda_nueva = st.selectbox("Asignar a Banda", lista_bandas + ["Sin Asignar"])
                    ocup = len(hembras_activas_df[(hembras_activas_df["Banda"].astype(str).str.strip() == banda_nueva) & (hembras_activas_df["ID_Animal"].astype(str).str.strip() != cerda_sel)])
                    sobrecupo = banda_nueva != "Sin Asignar" and ocup >= CUPO_BANDA
                    if sobrecupo:
                        st.error(f"🚫 {banda_nueva} ya alcanzó su cupo ({CUPO_BANDA}).")
                    if st.button("💾 Guardar Banda Manual", disabled=sobrecupo):
                        poner(df_rep, "ID_Animal", cerda_sel, Banda=banda_nueva)
                        guardar_hoja("Reproductores", df_rep, "Banda manual", f"{cerda_sel} -> {banda_nueva}")
                        flash(f"{cerda_sel} asignada a {banda_nueva}.")
                        st.rerun()

    with tab2:
        if hembras_activas_df.empty:
            st.info("No hay hembras activas.")
        else:
            hembras_activas_df["Banda_Limpia"] = hembras_activas_df["Banda"].astype(str).str.strip().replace("", "Sin Asignar")
            resumen = []
            for b in lista_bandas:
                sub = hembras_activas_df[hembras_activas_df["Banda_Limpia"] == b]
                libre = CUPO_BANDA - len(sub)
                resumen.append({"Banda": b, "Cerdas Asignadas": len(sub), "Cupo Máximo": CUPO_BANDA, "Espacios Libres": max(libre, 0),
                                "Estado Banda": "🟢 Disponible" if libre > 0 else ("✅ Completa" if libre == 0 else "🔴 Sobrecupo"),
                                "IDs Cerdas": ", ".join(opciones_limpias(sub["ID_Animal"])) if not sub.empty else "—"})
            st.dataframe(pd.DataFrame(resumen), use_container_width=True, hide_index=True)
            sin_b = hembras_activas_df[~hembras_activas_df["Banda_Limpia"].isin(lista_bandas)]
            if not sin_b.empty:
                st.warning(f"⏳ Sin banda asignada: **{', '.join(opciones_limpias(sin_b['ID_Animal']))}**")

    with tab3:
        f_ancla = st.date_input("Fecha ancla de inseminación Banda 01", value=fecha_ancla)
        filas = []
        for idx, b in enumerate(lista_bandas):
            f_ins = f_ancla + timedelta(days=idx * INTERVALO_BANDAS)
            f_par = f_ins + timedelta(days=DIAS_GESTACION)
            f_des = f_par + timedelta(days=EDAD_DESTETE)
            cerdas_b = opciones_limpias(hembras_activas_df[hembras_activas_df["Banda"].astype(str).str.strip() == b]["ID_Animal"]) if not hembras_activas_df.empty else []
            filas.append({"Banda": b, "Cerdas": ", ".join(cerdas_b) if cerdas_b else "(Cupo libre)", "Inseminación": f_ins.strftime("%Y-%m-%d"),
                          "Parto (114d)": f_par.strftime("%Y-%m-%d"), f"Destete ({EDAD_DESTETE}d)": f_des.strftime("%Y-%m-%d"),
                          f"Re-Servicio (+{DIAS_CELO_POST_DESTETE}d)": (f_des + timedelta(days=DIAS_CELO_POST_DESTETE)).strftime("%Y-%m-%d"),
                          f"Salida {PESO_META:.0f}kg ({EDAD_META}d)": (f_par + timedelta(days=EDAD_META)).strftime("%Y-%m-%d")})
        st.dataframe(pd.DataFrame(filas), use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 5: REPRODUCCIÓN
# ==============================================================================
elif menu == "🧬 Reproducción (IA y Partos)":
    st.markdown('<div class="main-header">🧬 Gestión Reproductiva (Inseminación Artificial)</div>', unsafe_allow_html=True)

    elegibles_df = hembras_activas_df[
        (hembras_activas_df["Estado"].astype(str).str.strip() == "Vacía")
        & (~hembras_activas_df["ID_Animal"].astype(str).str.strip().isin(cerdas_con_ciclo_abierto))
    ] if not hembras_activas_df.empty else pd.DataFrame()
    lista_ia = opciones_limpias(elegibles_df["ID_Animal"]) if not elegibles_df.empty else []
    verracos = opciones_limpias(verracos_activos_df["ID_Animal"]) if not verracos_activos_df.empty else []
    op_recelador = [f"Sí ({v})" for v in verracos] + ["Sí (Verraco Externo)", "No"]

    t1, t2, t3, t4 = st.tabs(["1️⃣ Registrar Inseminación", "2️⃣ Confirmar Preñez / Falla", "3️⃣ Registrar Parto", f"4️⃣ Registrar Destete ({EDAD_DESTETE}d)"])

    with t1:
        if not lista_ia:
            st.warning("⚠️ No hay cerdas **Vacías** (sin ciclo abierto) elegibles para inseminar.")
        else:
            c1, c2 = st.columns(2)
            cerda_ia = c1.selectbox("Cerda a Inseminar (solo Vacías)", lista_ia)
            info_c = elegibles_df[elegibles_df["ID_Animal"].astype(str).str.strip() == cerda_ia].iloc[0]
            banda_c = str(info_c.get("Banda", "")).strip() or "Sin Asignar"
            raza_c = str(info_c["Linea_Genetica"]).strip()
            st.caption(f"Genética **{cerda_ia}**: `{raza_c}` | Banda: `{banda_c}`")
            f_serv = c2.date_input("Fecha de Inseminación", value=hoy, min_value=hoy - timedelta(days=114), max_value=hoy)
            semen_raza = c1.selectbox("Línea / Raza del Semen", RAZAS_SEMEN)
            recelador = c2.selectbox("Estímulo con Verraco Recelador", op_recelador)
            costo_ia = c1.number_input("Costo Total Servicio / Pajillas ($)", min_value=0.0, value=COSTO_IA_DEFAULT, step=5000.0) if es_admin else COSTO_IA_DEFAULT
            f_parto_est = f_serv + timedelta(days=DIAS_GESTACION)
            st.info(f"📅 Fecha probable de parto (+{DIAS_GESTACION} d): **{f_parto_est.strftime('%Y-%m-%d')}**")

            if st.button("💾 Guardar Inseminación"):
                if cerda_ia in cerdas_con_ciclo_abierto:
                    st.error(f"🚫 {cerda_ia} ya tiene un ciclo abierto.")
                else:
                    nid = generar_siguiente_id(df_repro, "ID_Evento", "INS")
                    df_repro = pd.concat([df_repro, pd.DataFrame([{
                        "ID_Evento": nid, "ID_Cerda": cerda_ia, "Raza_Cerda": raza_c, "Banda": banda_c,
                        "Fecha_Servicio": f_serv.strftime("%Y-%m-%d"), "Tipo_Servicio": "Inseminación Artificial",
                        "Macho_O_Semen": semen_raza, "Uso_Recelador": recelador, "Costo_Servicio": costo_ia,
                        "Fecha_Eco_28d": (f_serv + timedelta(days=28)).strftime("%Y-%m-%d"), "Estado_Prenez": "Pendiente Eco",
                        "Fecha_Prob_Parto": f_parto_est.strftime("%Y-%m-%d"), "Fecha_Real_Parto": "", "Nacidos_Vivos": 0,
                        "Mortinatos": 0, "Momias": 0, "Nombre_Lote_Asignado": "",
                        "Fecha_Prob_Destete": (f_parto_est + timedelta(days=EDAD_DESTETE)).strftime("%Y-%m-%d"),
                        "Destetados_Reales": 0, "Peso_Destete_Total_Kg": 0, "Costo_Por_Lechon": 0}])], ignore_index=True)
                    poner(df_rep, "ID_Animal", cerda_ia, Estado="Inseminada", Fecha_Ultimo_Cambio_Estado=f_serv.strftime("%Y-%m-%d"))
                    sumar(df_rep, "ID_Animal", cerda_ia, "Costo_Acumulado_Ciclo", costo_ia)
                    guardar_hojas_seguro([("Reproduccion", df_repro), ("Reproductores", df_rep)], "Inseminación", f"{nid} {cerda_ia}")
                    flash(f"Servicio {nid} registrado para {cerda_ia}. Parto probable: {f_parto_est}.")
                    st.rerun()

    with t2:
        pend = df_repro[df_repro["Estado_Prenez"].astype(str).str.strip().isin(["Pendiente Eco", "Preñada"])]
        if pend.empty:
            st.info("No hay servicios pendientes de diagnóstico.")
        else:
            ops = (pend["ID_Evento"].astype(str) + " | " + pend["ID_Cerda"].astype(str) + " [" + pend["Estado_Prenez"].astype(str).str.strip() + "]").tolist()
            ev_sel = st.selectbox("Seleccionar Evento", ops)
            id_ev = ev_sel.split(" | ")[0].strip()
            fila = pend[mk(pend, "ID_Evento", id_ev)].iloc[0]
            if str(fila["Estado_Prenez"]).strip() == "Pendiente Eco":
                res = st.selectbox("Resultado Ecografía / Chequeo", ["Preñada", "Repitió Celo"])
                confirmar = True
            else:
                st.warning("⚠️ Esta cerda ya tiene **Preñez Confirmada**. Solo cámbialo si hubo aborto o pérdida.")
                res = st.selectbox("Novedad en Preñez", ["Aborto", "Repitió Celo"])
                confirmar = st.checkbox("Confirmo cerrar esta preñez por novedad reproductiva")
            if st.button("💾 Actualizar Estado Reproductivo", disabled=not confirmar):
                cid = str(fila["ID_Cerda"]).strip()
                poner(df_repro, "ID_Evento", id_ev, Estado_Prenez=res)
                if res == "Preñada":
                    poner(df_rep, "ID_Animal", cid, Estado="Preñada")
                else:
                    poner(df_rep, "ID_Animal", cid, Estado="Vacía", Fecha_Ultimo_Cambio_Estado=hoy.strftime("%Y-%m-%d"))
                    sumar(df_rep, "ID_Animal", cid, "Repeticiones" if res == "Repitió Celo" else "Abortos", 1)
                guardar_hojas_seguro([("Reproduccion", df_repro), ("Reproductores", df_rep)], "Diagnóstico", f"{id_ev} {cid} -> {res}")
                flash("Estado reproductivo actualizado.")
                st.rerun()

    with t3:
        pren = df_repro[df_repro["Estado_Prenez"].astype(str).str.strip() == "Preñada"]
        if pren.empty:
            st.info("No hay cerdas preñadas pendientes de parto.")
        else:
            ops = (pren["ID_Evento"].astype(str) + " | " + pren["ID_Cerda"].astype(str) + " (" + pren["Macho_O_Semen"].astype(str) + ")").tolist()
            ev_p = st.selectbox("Cerda que Parió", ops)
            id_ev_p = ev_p.split(" | ")[0].strip()
            fila_p = pren[mk(pren, "ID_Evento", id_ev_p)].iloc[0]
            f_serv_p = parse_fecha(fila_p["Fecha_Servicio"]) or (hoy - timedelta(days=150))
            c1, c2, c3, c4 = st.columns(4)
            f_parto_r = c1.date_input("Fecha Real de Parto", value=hoy, min_value=f_serv_p, max_value=hoy)
            vivos = c2.number_input("Nacidos Vivos", min_value=1, max_value=25, value=12)
            mortinatos = c3.number_input("Mortinatos", min_value=0, max_value=15, value=0)
            momias = c4.number_input("Momias", min_value=0, max_value=15, value=0)
            sig = generar_numero_lote_siguiente(df_lotes)
            cid_p = str(fila_p["ID_Cerda"]).strip()
            nombre_lote = st.text_input("Nombre del Nuevo Lote", value=f"LOTE-{sig:03d}-{cid_p}")
            corral_parto = st.text_input("Corral / Paridera", value=f"Paridera-{cid_p}")
            dias_gest = (f_parto_r - f_serv_p).days
            if not 105 <= dias_gest <= 125:
                st.warning(f"⚠️ Gestación de {dias_gest} días (lo normal es ~114). Verifica la fecha.")

            if st.button("💾 Registrar Parto y Crear Lote Lactante"):
                nl = nombre_lote.strip()
                if not nl:
                    st.error("Escribe un nombre de lote.")
                elif nl in opciones_limpias(df_lotes["ID_Lote"]):
                    st.error("Ya existe un lote con ese nombre.")
                else:
                    m_c = mk(df_rep, "ID_Animal", cid_p)
                    costo_ciclo = num(df_rep.loc[m_c, "Costo_Acumulado_Ciclo"].iloc[0]) if m_c.any() else 0.0
                    poner(df_repro, "ID_Evento", id_ev_p, Estado_Prenez="En Lactancia", Fecha_Real_Parto=f_parto_r.strftime("%Y-%m-%d"),
                          Nacidos_Vivos=vivos, Mortinatos=mortinatos, Momias=momias, Nombre_Lote_Asignado=nl,
                          Fecha_Prob_Destete=(f_parto_r + timedelta(days=EDAD_DESTETE)).strftime("%Y-%m-%d"))
                    df_lotes = pd.concat([df_lotes, pd.DataFrame([{
                        "ID_Lote": nl, "Madre_Origen": cid_p, "Raza_Cruce": f"{fila_p['Raza_Cerda']} × {fila_p['Macho_O_Semen']}",
                        "Corral": corral_parto, "Etapa": "Lactancia", "Fecha_Inicio": f_parto_r.strftime("%Y-%m-%d"),
                        "Edad_Inicial_Dias": 0, "Cant_Inicial": vivos, "Cant_Actual": vivos, "Peso_Prom_Inicial_Kg": PESO_NAC,
                        "Peso_Prom_Actual_Kg": PESO_NAC, "Kg_Alimento_Consumido": 0.0, "Costo_Inicial_Lechones": costo_ciclo,
                        "Costo_Alimento": 0.0, "Costo_Sanidad": 0.0, "Estado": "Activo"}])], ignore_index=True)
                    poner(df_rep, "ID_Animal", cid_p, Estado="Lactante", Costo_Acumulado_Ciclo=0.0, Fecha_Ultimo_Cambio_Estado=f_parto_r.strftime("%Y-%m-%d"))
                    sumar(df_rep, "ID_Animal", cid_p, "Partos", 1)
                    guardar_hojas_seguro([("Reproduccion", df_repro), ("Lotes_Engorde", df_lotes), ("Reproductores", df_rep)], "Parto", f"{cid_p} -> {nl} ({vivos} vivos)")
                    flash(f"Parto registrado. Lote {nl} creado.")
                    st.rerun()

    with t4:
        lact = df_repro[df_repro["Estado_Prenez"].astype(str).str.strip() == "En Lactancia"]
        if lact.empty:
            st.info("No hay camadas en lactancia.")
        else:
            ops = (lact["ID_Evento"].astype(str) + " | " + lact["ID_Cerda"].astype(str) + " -> " + lact["Nombre_Lote_Asignado"].astype(str)).tolist()
            ev_d = st.selectbox("Camada a Destetar", ops)
            id_ev_d = ev_d.split(" | ")[0].strip()
            fila_d = lact[mk(lact, "ID_Evento", id_ev_d)].iloc[0]
            lote_id = str(fila_d["Nombre_Lote_Asignado"]).strip()
            m_lote = mk(df_lotes, "ID_Lote", lote_id)
            cant_lote = int(num(df_lotes.loc[m_lote, "Cant_Actual"].iloc[0])) if m_lote.any() else int(num(fila_d["Nacidos_Vivos"]))
            f_parto_d = parse_fecha(fila_d["Fecha_Real_Parto"]) or hoy
            if cant_lote < 1:
                st.error("El lote no tiene lechones vivos registrados. Corrige el lote en 'Correcciones' antes de destetar.")
            else:
                c1, c2, c3 = st.columns(3)
                f_dest = c1.date_input("Fecha de Destete", value=hoy, min_value=f_parto_d, max_value=hoy)
                dest_reales = c2.number_input("Lechones Destetados", min_value=1, max_value=cant_lote, value=cant_lote)
                peso_tot = c3.number_input("Peso Total Camada (kg)", min_value=1.0, value=float(round(dest_reales * PESO_DEST_21D, 1)))
                corral_dest = st.text_input("Corral de Precebo (Fase 0)", value="Precebo-1")
                if st.button("💾 Confirmar Destete e Iniciar Fase 0"):
                    cid = str(fila_d["ID_Cerda"]).strip()
                    m_c = mk(df_rep, "ID_Animal", cid)
                    costo_lact = num(df_rep.loc[m_c, "Costo_Acumulado_Ciclo"].iloc[0]) if m_c.any() else 0.0
                    costo_prev = float(to_num(df_lotes.loc[m_lote, "Costo_Inicial_Lechones"]).sum()) + float(to_num(df_lotes.loc[m_lote, "Costo_Sanidad"]).sum())
                    costo_lech = round((costo_prev + costo_lact) / max(dest_reales, 1), 0)
                    peso_prom = round(peso_tot / dest_reales, 2)
                    poner(df_repro, "ID_Evento", id_ev_d, Estado_Prenez="Destetada", Destetados_Reales=dest_reales, Peso_Destete_Total_Kg=peso_tot, Costo_Por_Lechon=costo_lech)
                    poner(df_lotes, "ID_Lote", lote_id, Etapa="Fase 0", Corral=corral_dest, Cant_Actual=dest_reales, Cant_Inicial=dest_reales,
                          Peso_Prom_Inicial_Kg=peso_prom, Peso_Prom_Actual_Kg=peso_prom, Fecha_Inicio=f_dest.strftime("%Y-%m-%d"),
                          Edad_Inicial_Dias=(f_dest - f_parto_d).days)
                    sumar(df_lotes, "ID_Lote", lote_id, "Costo_Inicial_Lechones", costo_lact)
                    poner(df_rep, "ID_Animal", cid, Estado="Vacía", Costo_Acumulado_Ciclo=0.0, Fecha_Ultimo_Cambio_Estado=f_dest.strftime("%Y-%m-%d"))
                    guardar_hojas_seguro([("Reproduccion", df_repro), ("Lotes_Engorde", df_lotes), ("Reproductores", df_rep)], "Destete", f"{lote_id} {dest_reales} lechones")
                    flash(f"Destete completado. {lote_id} entra a Fase 0.")
                    st.rerun()

    st.divider()
    st.subheader("Historial Reproductivo")
    st.dataframe(vista(df_repro, "Reproduccion"), use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 6: LOTES, CURVA Y FASES
# ==============================================================================
elif menu == "🐖 Lotes, Curva y Fases":
    st.markdown('<div class="main-header">🐖 Control Productivo, Curva y Fases Nutricionales</div>', unsafe_allow_html=True)
    with st.expander(f"📋 Tabla de Fases (Destete {EDAD_DESTETE}d → {PESO_META:.0f} kg a los {EDAD_META} días)"):
        dpv = pd.DataFrame(PROGRAMA_FASES)
        dpv["Acumulado_Kg"] = dpv["kg_cerdo"].cumsum()
        dpv.columns = ["Fase", "Edad Inicio (d)", "Edad Fin (d)", "Peso Inicio (kg)", "Peso Fin (kg)", "Kg / Cerdo", "Siguiente Fase", "Kg Acumulados"]
        st.dataframe(dpv, use_container_width=True, hide_index=True)

    if lotes_activos.empty:
        st.info("No hay lotes activos.")
    else:
        filas = []
        for _, l in lotes_activos.iterrows():
            lid = str(l["ID_Lote"]).strip()
            ev = evaluar_fase_lote(l, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
            edad = ev["edad_actual"]
            cant_ini, cant_act = int(num(l["Cant_Inicial"])), int(num(l["Cant_Actual"]))
            p_ini, p_act, kg_alim = num(l["Peso_Prom_Inicial_Kg"]), num(l["Peso_Prom_Actual_Kg"]), num(l["Kg_Alimento_Consumido"])
            c_tot = num(l["Costo_Inicial_Lechones"]) + num(l["Costo_Alimento"]) + num(l["Costo_Sanidad"])
            dias_trans = max(edad - int(num(l.get("Edad_Inicial_Dias", 0))), 1)
            gdp = ((p_act - p_ini) / dias_trans) * 1000.0
            p_esp = peso_esperado_por_edad(edad, PESO_NAC, PESO_DEST_21D, EDAD_DESTETE, PROGRAMA_FASES)
            kg_vend = float(to_num(ventas_v[mk(ventas_v, "ID_Origen", lid)]["Peso_Pie_O_Kilos"]).sum()) if not ventas_v.empty else 0.0
            ganado = max((p_act * cant_act) + kg_vend - p_ini * max(cant_ini, cant_act), 0.1)
            ca = kg_alim / ganado if kg_alim > 0 else 0.0
            estado_fase = (f"✅ Completada → {ev['siguiente_fase']}" if (ev["kg_meta_lote"] > 0 and ev["kg_consumidos_fase"] >= ev["kg_meta_lote"])
                           else f"{ev['kg_consumidos_fase']:.1f} / {ev['kg_meta_lote']:.1f} kg")
            fila = {"Lote": lid, "Cerdos (Act/Ini)": f"{cant_act}/{cant_ini}", "Edad (d)": edad, "Fase Reg.": ev["fase_registrada"],
                    "Fase Edad": ev["fase_por_edad"], "Alimento Fase": estado_fase, "Peso Real (kg)": round(p_act, 1),
                    "Curva Hoy (kg)": round(p_esp, 1), "Cumpl. (%)": round(p_act / max(p_esp, 0.1) * 100, 1),
                    "GDP (g/d)": round(gdp), "Conv. Alim.": round(ca, 2)}
            if es_admin:
                fila["Costo Activo ($)"] = round(c_tot)
                fila["Punto Eq. ($/kg)"] = round(c_tot / max(p_act * cant_act, 1.0))
            filas.append(fila)
        st.subheader("📊 Seguimiento de Lotes Activos")
        st.dataframe(pd.DataFrame(filas), use_container_width=True, hide_index=True)

        st.divider()
        ids_lotes = opciones_limpias(lotes_activos["ID_Lote"])
        c1, c2 = st.columns(2)
        with c1:
            st.subheader("⚖️ Registrar Pesaje / Cambiar de Fase")
            lote_edit = st.selectbox("Seleccionar Lote", ids_lotes)
            fila_le = lotes_activos[mk(lotes_activos, "ID_Lote", lote_edit)].iloc[0]
            ev_le = evaluar_fase_lote(fila_le, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
            st.caption(f"Fase registrada: **{ev_le['fase_registrada']}** | Por edad: **{ev_le['fase_por_edad']}** | Siguiente: **{ev_le['siguiente_fase']}**")
            f_pes = st.date_input("Fecha del pesaje", value=hoy, max_value=hoy, key="f_pes")
            nuevo_peso = st.number_input("Peso Promedio Actual (kg)", min_value=0.5, max_value=250.0, value=float(max(num(fila_le["Peso_Prom_Actual_Kg"]), 0.5)), step=0.5)
            ops_et = ["Lactancia"] + [f["fase"] for f in PROGRAMA_FASES]
            et_act = str(fila_le["Etapa"]).strip()
            nueva_etapa = st.selectbox("Fase / Etapa Nutricional", ops_et, index=ops_et.index(et_act) if et_act in ops_et else 1)
            nuevo_corral = st.text_input("Corral", value=str(fila_le["Corral"]))
            if st.button("💾 Guardar Pesaje / Cambio de Fase"):
                poner(df_lotes, "ID_Lote", lote_edit, Peso_Prom_Actual_Kg=nuevo_peso, Etapa=nueva_etapa, Corral=nuevo_corral)
                df_pes = pd.concat([df_pes, pd.DataFrame([{"Fecha": f_pes.strftime("%Y-%m-%d"), "ID_Lote": lote_edit, "Peso_Prom_Kg": nuevo_peso,
                                                           "Cant_Animales": int(num(fila_le["Cant_Actual"])), "Registrado_Por": usuario_actual()}])], ignore_index=True)
                guardar_hojas_seguro([("Lotes_Engorde", df_lotes), ("Pesajes", df_pes)], "Pesaje/Fase", f"{lote_edit} {nuevo_peso} kg {nueva_etapa}")
                flash(f"Lote {lote_edit} actualizado.")
                st.rerun()

        with c2:
            st.subheader("🔗 Fusionar Lotes")
            if not es_admin:
                st.info("La fusión de lotes la realiza el administrador.")
            elif len(ids_lotes) < 2:
                st.info("Se necesitan al menos 2 lotes activos.")
            else:
                l1 = st.selectbox("Lote A (Principal)", ids_lotes, key="u1")
                l2 = st.selectbox("Lote B (se integra al A)", [x for x in ids_lotes if x != l1], key="u2")
                r1 = lotes_activos[mk(lotes_activos, "ID_Lote", l1)].iloc[0]
                r2 = lotes_activos[mk(lotes_activos, "ID_Lote", l2)].iloc[0]
                ev1 = evaluar_fase_lote(r1, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
                ev2 = evaluar_fase_lote(r2, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
                dif_edad = abs(ev1["edad_actual"] - ev2["edad_actual"])
                if dif_edad > 14:
                    st.warning(f"⚠️ Diferencia de edad alta ({dif_edad} d: {ev1['edad_actual']} vs {ev2['edad_actual']}). Mezclar edades distintas genera competencia y desfase nutricional.")
                nuevo_nom = st.text_input("Nombre Lote Unificado", value=f"{l1}+{l2}").strip()
                ops_u = [f["fase"] for f in PROGRAMA_FASES] + ["Lactancia"]
                etapa_u = st.selectbox("Etapa del lote unificado", ops_u,
                                       index=ops_u.index(ev1["fase_registrada"]) if ev1["fase_registrada"] in ops_u else 0)
                conf_f = st.checkbox("Confirmo fusionar estos lotes (no se puede deshacer automáticamente)")
                nombre_ok = bool(nuevo_nom) and (nuevo_nom in (l1, l2) or nuevo_nom not in opciones_limpias(df_lotes["ID_Lote"]))
                if not nombre_ok:
                    st.error("Ese nombre ya existe o está vacío.")
                if st.button("🔗 Fusionar y Migrar Historiales", disabled=not (conf_f and nombre_ok)):
                    c1n, c2n = int(num(r1["Cant_Actual"])), int(num(r2["Cant_Actual"]))
                    tot = c1n + c2n
                    w = lambda a, b: (c1n * a + c2n * b) / max(tot, 1)
                    edad_prom = int(round(w(ev1["edad_actual"], ev2["edad_actual"])))
                    ini1, ini2 = int(num(r1["Cant_Inicial"])), int(num(r2["Cant_Inicial"]))
                    p_ini_u = (ini1 * num(r1["Peso_Prom_Inicial_Kg"]) + ini2 * num(r2["Peso_Prom_Inicial_Kg"])) / max(ini1 + ini2, 1)
                    suma_c = lambda col: num(r1[col]) + num(r2[col])
                    poner(df_lotes, "ID_Lote", l1, Madre_Origen=f"{r1['Madre_Origen']} + {r2['Madre_Origen']}",
                          Raza_Cruce=f"Mixto ({r1['Raza_Cruce']} / {r2['Raza_Cruce']})", Etapa=etapa_u, Cant_Inicial=ini1 + ini2, Cant_Actual=tot,
                          Fecha_Inicio=hoy.strftime("%Y-%m-%d"), Edad_Inicial_Dias=edad_prom, Peso_Prom_Inicial_Kg=round(p_ini_u, 2),
                          Peso_Prom_Actual_Kg=round(w(num(r1["Peso_Prom_Actual_Kg"]), num(r2["Peso_Prom_Actual_Kg"])), 2),
                          Kg_Alimento_Consumido=suma_c("Kg_Alimento_Consumido"), Costo_Inicial_Lechones=suma_c("Costo_Inicial_Lechones"),
                          Costo_Alimento=suma_c("Costo_Alimento"), Costo_Sanidad=suma_c("Costo_Sanidad"))
                    poner(df_lotes, "ID_Lote", l1, ID_Lote=nuevo_nom)
                    df_lotes = df_lotes[~mk(df_lotes, "ID_Lote", l2)].reset_index(drop=True)
                    pares = [("Lotes_Engorde", df_lotes)]
                    for hoja, dfx, col in [("Consumo_Alimento", df_consumo, "ID_Destino"), ("Sanidad_Eventos", df_sanidad, "ID_Destino"),
                                           ("Ventas", df_ventas, "ID_Origen"), ("Pesajes", df_pes, "ID_Lote"), ("Reproduccion", df_repro, "Nombre_Lote_Asignado")]:
                        if not dfx.empty:
                            m_x = dfx[col].astype(str).str.strip().isin([l1, l2])
                            if m_x.any():
                                dfx.loc[m_x, col] = nuevo_nom
                                pares.append((hoja, dfx))
                    guardar_hojas_seguro(pares, "Fusión de lotes", f"{l1}+{l2} -> {nuevo_nom} ({tot} cerdos)")
                    flash(f"Lotes unidos en {nuevo_nom} ({tot} cerdos) con historial migrado.")
                    st.rerun()

        st.divider()
        st.subheader("📈 Historial de Pesajes")
        lote_h = st.selectbox("Ver historial del lote", ids_lotes, key="lh")
        hp = df_pes[mk(df_pes, "ID_Lote", lote_h)].copy()
        if hp.empty:
            st.info("Aún no hay pesajes registrados para este lote.")
        else:
            hp["Fecha"] = pd.to_datetime(hp["Fecha"], errors="coerce")
            hp["Peso_Prom_Kg"] = to_num(hp["Peso_Prom_Kg"])
            hp = hp.sort_values("Fecha")
            hp["GDP (g/d)"] = (hp["Peso_Prom_Kg"].diff() / hp["Fecha"].diff().dt.days.replace(0, np.nan) * 1000).round(0)
            figp = go.Figure(go.Scatter(x=hp["Fecha"], y=hp["Peso_Prom_Kg"], mode="lines+markers", name="Peso real"))
            figp.update_layout(height=320, yaxis_title="Peso promedio (kg)")
            st.plotly_chart(figp, use_container_width=True)
            st.dataframe(hp[["Fecha", "Peso_Prom_Kg", "GDP (g/d)", "Cant_Animales", "Registrado_Por"]], use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 7: BODEGA, ARQUEO Y BOTIQUÍN
# ==============================================================================
elif menu == "🌾 Bodega, Arqueo y Botiquín":
    st.markdown('<div class="main-header">🌾 Bodega, Conciliación de Inventario y Botiquín</div>', unsafe_allow_html=True)
    tab_b1, tab_b2, tab_b3 = st.tabs(["🍽️ Servir Alimento a Cerdos", "🔍 Conciliación y Arqueo Físico", "📦 Ingresar Compra a Bodega"])

    with tab_b1:
        st.subheader("🍽️ Registrar Consumo de Concentrado")
        conc_disp = df_bodega[(df_bodega["Categoria_Insumo"].astype(str).str.strip() == "Concentrado") & (to_num(df_bodega["Saldo_Disponible"]) > 0)].copy()
        if conc_disp.empty:
            st.warning("No hay concentrado con saldo disponible en bodega.")
        else:
            dest_tipo = st.selectbox("Destino del Alimento", ["Lote de Engorde", "Cerda Madre / Verraco"])
            lista_dest = opciones_limpias(lotes_activos["ID_Lote"]) if dest_tipo == "Lote de Engorde" else opciones_limpias(reproductores_activos_df["ID_Animal"])
            if not lista_dest:
                st.warning("No hay animales/lotes activos para este destino.")
            else:
                id_dest = st.selectbox("Seleccionar Destino", lista_dest)
                conc_disp["_Clave"] = (conc_disp["Nombre_Insumo"].astype(str).str.strip() + " | " + conc_disp["Presentacion"].astype(str).str.strip()
                                       + " | " + conc_disp["Contenido_Por_Unidad"].astype(str).str.strip() + " " + conc_disp["Unidad_Medida"].astype(str).str.strip())
                claves = opciones_limpias(conc_disp["_Clave"])
                sug = claves[0]
                if dest_tipo == "Lote de Engorde":
                    fila_ld = lotes_activos[mk(lotes_activos, "ID_Lote", id_dest)].iloc[0]
                    ev_ld = evaluar_fase_lote(fila_ld, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
                    st.info(f"📌 Fase registrada: **{ev_ld['fase_registrada']}** | Consumido: **{ev_ld['kg_consumidos_fase']:.1f} / {ev_ld['kg_meta_lote']:.1f} kg**")
                    sug = next((k for k in claves if k.split(" | ")[0].strip() == ev_ld["fase_registrada"]), sug)
                clave_sel = st.selectbox("Concentrado / Presentación", claves, index=claves.index(sug))
                sub = conc_disp[conc_disp["_Clave"] == clave_sel]
                nom_c = str(sub.iloc[0]["Nombre_Insumo"]).strip()
                pres_c = str(sub.iloc[0]["Presentacion"]).strip()
                und_c = str(sub.iloc[0]["Unidad_Medida"]).strip()
                cont_c = num(sub.iloc[0]["Contenido_Por_Unidad"])
                saldo_c = float(to_num(sub["Saldo_Disponible"]).sum())
                st.caption(f"Disponible ({pres_c} de {cont_c:g} {und_c}): **{saldo_c:.2f} {und_c}**")
                f_cons = st.date_input("Fecha del consumo", value=hoy, max_value=hoy, key="f_cons")
                kg_serv = st.number_input(f"Cantidad Servida ({und_c})", min_value=min(0.1, saldo_c), max_value=saldo_c, value=min(10.0, saldo_c), step=0.5)
                costo_fifo, plan, faltante = calcular_fifo_bodega(df_bodega, "Concentrado", nom_c, pres_c, und_c, kg_serv, contenido_unidad=cont_c)
                if es_admin:
                    st.caption(f"Costo FIFO a cargar: ${costo_fifo:,.0f}")
                if st.button("💾 Descontar Alimento y Cargar Costo"):
                    if faltante > 1e-4:
                        st.error("🚫 Saldo insuficiente en bodega.")
                    else:
                        aplicar_plan(df_bodega, plan)
                        cid = generar_siguiente_id(df_consumo, "ID_Consumo", "CON")
                        df_consumo = pd.concat([df_consumo, pd.DataFrame([{
                            "Fecha": f_cons.strftime("%Y-%m-%d"), "Destino_Tipo": dest_tipo, "ID_Destino": id_dest, "Tipo_Concentrado": nom_c,
                            "Kilos_Servidos": kg_serv, "Costo_Total": round(costo_fifo), "ID_Consumo": cid, "Registrado_Por": usuario_actual(),
                            "Estado_Registro": "Vigente",
                            "Detalle_Reversion": json.dumps({"plan": plan_a_json(plan), "dest_tipo": dest_tipo, "destino": id_dest, "kg": kg_serv, "costo": costo_fifo})}])], ignore_index=True)
                        if dest_tipo == "Lote de Engorde":
                            sumar(df_lotes, "ID_Lote", id_dest, "Kg_Alimento_Consumido", kg_serv)
                            sumar(df_lotes, "ID_Lote", id_dest, "Costo_Alimento", costo_fifo)
                            pares = [("Bodega", df_bodega), ("Consumo_Alimento", df_consumo), ("Lotes_Engorde", df_lotes)]
                        else:
                            sumar(df_rep, "ID_Animal", id_dest, "Costo_Acumulado_Ciclo", costo_fifo)
                            pares = [("Bodega", df_bodega), ("Consumo_Alimento", df_consumo), ("Reproductores", df_rep)]
                        guardar_hojas_seguro(pares, "Consumo de alimento", f"{cid} {nom_c} {kg_serv} {und_c} -> {id_dest}")
                        flash(f"{cid}: descontados {kg_serv} {und_c} de {nom_c} para {id_dest}.")
                        st.rerun()

    with tab_b2:
        st.subheader("🔍 Conciliación Contable vs. Conteo Físico")
        if df_bodega.empty:
            st.info("Aún no hay productos en bodega.")
        else:
            _bd = df_bodega.copy()
            _bd["Clave_Arqueo"] = _bd["Categoria_Insumo"].astype(str).str.strip() + " | " + _bd["Nombre_Insumo"].astype(str).str.strip() + " (" + _bd["Unidad_Medida"].astype(str).str.strip() + ")"
            clave_arq = st.selectbox("Producto (Categoría | Nombre | Unidad):", opciones_limpias(_bd["Clave_Arqueo"]))
            sub_b = _bd[_bd["Clave_Arqueo"] == clave_arq]
            cat_p, nom_p = str(sub_b.iloc[0]["Categoria_Insumo"]).strip(), str(sub_b.iloc[0]["Nombre_Insumo"]).strip()
            pres_p, und_p = str(sub_b.iloc[-1]["Presentacion"]).strip(), str(sub_b.iloc[0]["Unidad_Medida"]).strip()
            tam_def = num(sub_b["Contenido_Por_Unidad"].iloc[-1], 1.0)
            comprado = float((to_num(sub_b["Unidades_Compradas"]) * to_num(sub_b["Contenido_Por_Unidad"])).sum())
            saldo_reg = float(to_num(sub_b["Saldo_Disponible"]).sum())
            consumo_int = vendido_ext = 0.0
            if cat_p == "Concentrado":
                consumo_int = float(to_num(consumo_v[mk(consumo_v, "Tipo_Concentrado", nom_p)]["Kilos_Servidos"]).sum()) if not consumo_v.empty else 0.0
                if not ventas_v.empty:
                    vc = ventas_v[ventas_v["Linea_Negocio"].astype(str).str.contains("Concentrado|Cuido", na=False) & mk(ventas_v, "ID_Origen", nom_p)]
                    vendido_ext = float(to_num(vc["Peso_Pie_O_Kilos"]).sum())
            elif not sanidad_v.empty:
                consumo_int = float(to_num(sanidad_v[mk(sanidad_v, "Medicamento", nom_p) & mk(sanidad_v, "Unidad_Medida", und_p)]["Cantidad_Aplicada"]).sum())
            saldo_teo = round(comprado - consumo_int - vendido_ext, 2)

            cf0, cf1, cf2 = st.columns(3)
            tam_p = cf0.number_input(f"Contenido por {pres_p} cerrado ({und_p})", min_value=0.1, value=max(tam_def, 1.0), step=1.0)
            cerrados = int(max(saldo_teo, 0.0) // max(tam_p, 0.1))
            sueltos = round(max(saldo_teo, 0.0) % max(tam_p, 0.1), 2)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("📐 Saldo Teórico", f"{saldo_teo:,.1f} {und_p}", delta=f"{cerrados} {pres_p}s + {sueltos} {und_p}")
            m2.metric("💾 Saldo en Tabla", f"{saldo_reg:,.1f} {und_p}", delta=f"Descuadre libro: {saldo_reg - saldo_teo:+.1f}")
            m3.metric("🐖 Consumo Interno", f"{consumo_int:,.1f} {und_p}")
            m4.metric("🚚 Vendido a Terceros", f"{vendido_ext:,.1f} {und_p}")
            und_fis = cf1.number_input(f"{pres_p}s cerrados contados", min_value=0, value=cerrados, step=1)
            suel_fis = cf2.number_input(f"{und_p} sueltos (báscula / frasco abierto)", min_value=0.0, value=float(sueltos), step=0.5)
            total_fis = und_fis * tam_p + suel_fis
            dif = round(total_fis - saldo_teo, 2)
            if abs(dif) <= 0.5:
                st.success(f"✅ **CONCILIADO:** el conteo ({total_fis:.1f} {und_p}) cuadra con los movimientos.")
            elif dif < 0:
                st.error(f"⚠️ **FALTANTE:** faltan **{abs(dif):.1f} {und_p}** frente al saldo teórico.")
            else:
                st.info(f"ℹ️ **SOBRANTE:** hay **{dif:.1f} {und_p}** más en físico que en movimientos.")

            if es_admin and abs(dif) > 0.5:
                st.markdown("**Ajuste de inventario (solo administrador)** — deja el libro igual al conteo físico y queda auditado.")
                if st.button("🧾 Registrar ajuste de inventario"):
                    if dif < 0:
                        costo_aj, plan_aj, falt_aj = calcular_fifo_bodega(df_bodega, cat_p, nom_p, None, und_p, abs(dif))
                        if falt_aj > 1e-4:
                            st.error("El saldo en tabla es menor que el faltante; corrige primero el descuadre en 'Correcciones'.")
                            st.stop()
                        aplicar_plan(df_bodega, plan_aj)
                        det = json.dumps({"plan": plan_a_json(plan_aj), "dest_tipo": "Ajuste", "destino": "MERMA", "kg": abs(dif), "costo": costo_aj})
                        if cat_p == "Concentrado":
                            cid = generar_siguiente_id(df_consumo, "ID_Consumo", "CON")
                            df_consumo = pd.concat([df_consumo, pd.DataFrame([{"Fecha": hoy.strftime("%Y-%m-%d"), "Destino_Tipo": "Ajuste de Inventario (Merma)", "ID_Destino": "MERMA",
                                "Tipo_Concentrado": nom_p, "Kilos_Servidos": abs(dif), "Costo_Total": round(costo_aj), "ID_Consumo": cid, "Registrado_Por": usuario_actual(),
                                "Estado_Registro": "Vigente", "Detalle_Reversion": det}])], ignore_index=True)
                            pares = [("Bodega", df_bodega), ("Consumo_Alimento", df_consumo)]
                        else:
                            sid = generar_siguiente_id(df_sanidad, "ID_Sanidad", "SAN")
                            df_sanidad = pd.concat([df_sanidad, pd.DataFrame([{"Fecha": hoy.strftime("%Y-%m-%d"), "ID_Destino": "BOTIQUIN", "Categoria": "Ajuste de Inventario (Merma)",
                                "Detalle_Sintoma": "Ajuste por arqueo", "Medicamento": nom_p, "Cantidad_Aplicada": abs(dif), "Unidad_Medida": und_p, "Costo": round(costo_aj),
                                "Dias_Retiro": 0, "Fecha_Fin_Retiro": "", "Estado_Caso": "Cerrado", "ID_Sanidad": sid, "Registrado_Por": usuario_actual(),
                                "Estado_Registro": "Vigente", "Detalle_Reversion": det}])], ignore_index=True)
                            pares = [("Bodega", df_bodega), ("Sanidad_Eventos", df_sanidad)]
                        guardar_hojas_seguro(pares, "Ajuste inventario (faltante)", f"{nom_p} -{abs(dif)} {und_p} (${costo_aj:,.0f})")
                        flash(f"Ajuste registrado: merma de {abs(dif):.1f} {und_p} (valor ${costo_aj:,.0f}).")
                    else:
                        ult_costo = num(sub_b["Costo_Por_Medida"].iloc[-1])
                        nid = generar_siguiente_id(df_bodega, "ID_Compra", "AJU")
                        df_bodega = pd.concat([df_bodega, pd.DataFrame([{"ID_Compra": nid, "Fecha": hoy.strftime("%Y-%m-%d"), "Categoria_Insumo": cat_p, "Nombre_Insumo": nom_p,
                            "Presentacion": pres_p, "Unidades_Compradas": round(dif / max(tam_p, 0.1), 4), "Contenido_Por_Unidad": tam_p, "Unidad_Medida": und_p,
                            "Precio_Unitario": 0, "Costo_Por_Medida": ult_costo, "Saldo_Disponible": dif}])], ignore_index=True)
                        guardar_hojas_seguro([("Bodega", df_bodega)], "Ajuste inventario (sobrante)", f"{nom_p} +{dif} {und_p}")
                        flash(f"Ajuste registrado: sobrante de {dif:.1f} {und_p} ingresado ({nid}).")
                    st.rerun()

    with tab_b3:
        st.subheader("📦 Registrar Compra de Concentrado o Medicamentos")
        if not es_admin:
            st.info("🔒 Las compras (con precios) las registra el administrador. Avísale cuando llegue mercancía.")
        else:
            cat_ins = st.selectbox("Categoría de Insumo", ["Concentrado", "Antibiótico / Inyectable", "Vacuna / Biológico", "Vitamina / Desparasitante"])
            if cat_ins == "Concentrado":
                nom_ins = st.selectbox("Tipo de Concentrado", LISTA_CONCENTRADOS)
                pres = st.selectbox("Presentación", ["Bulto", "Saco", "Granel"])
                und_med = "kg"
                cont_und = st.number_input("Kilos por Unidad / Bulto", min_value=1.0, value=40.0, step=1.0)
            else:
                nom_ins = st.text_input("Nombre del Medicamento / Vacuna", placeholder="Ej: Florfenicol Inyectable 30%")
                pres = st.selectbox("Presentación", ["Frasco", "Caja / Dosis", "Sobre / Bolsa"])
                und_med = st.selectbox("Unidad de Descuento", ["ml", "dosis", "g"])
                cont_und = st.number_input(f"Contenido por {pres} ({und_med})", min_value=1.0, value=100.0, step=1.0)
            f_comp = st.date_input("Fecha de compra", value=hoy, max_value=hoy, key="f_comp")
            cant_comp = st.number_input(f"Cantidad de {pres}s comprados", min_value=1, value=1)
            precio_u = st.number_input(f"Precio de Compra por {pres} ($)", min_value=0.0, value=0.0, step=1000.0)
            if st.button("💾 Ingresar Compra a Bodega"):
                if not str(nom_ins).strip():
                    st.error("Escribe el nombre del insumo.")
                elif precio_u <= 0:
                    st.error("Indica el precio de compra (necesario para costear correctamente).")
                else:
                    nid = generar_siguiente_id(df_bodega, "ID_Compra", "CMP")
                    df_bodega = pd.concat([df_bodega, pd.DataFrame([{
                        "ID_Compra": nid, "Fecha": f_comp.strftime("%Y-%m-%d"), "Categoria_Insumo": cat_ins, "Nombre_Insumo": str(nom_ins).strip(),
                        "Presentacion": pres, "Unidades_Compradas": cant_comp, "Contenido_Por_Unidad": cont_und, "Unidad_Medida": und_med,
                        "Precio_Unitario": precio_u, "Costo_Por_Medida": round(precio_u / max(cont_und, 1.0), 2), "Saldo_Disponible": cant_comp * cont_und}])], ignore_index=True)
                    guardar_hoja("Bodega", df_bodega, "Compra a bodega", f"{nid} {nom_ins} x{cant_comp} ${precio_u:,.0f}")
                    flash(f"Compra {nid} ingresada a bodega.")
                    st.rerun()

    st.divider()
    st.subheader("📊 Resumen de Bodega y Botiquín")
    if not df_bodega.empty:
        _r = df_bodega.copy()
        _r["Saldo_Num"] = to_num(_r["Saldo_Disponible"])
        _r["Valor_Fila"] = _r["Saldo_Num"] * to_num(_r["Costo_Por_Medida"])
        _r["Contenido_Por_Unidad"] = to_num(_r["Contenido_Por_Unidad"])
        res = _r.groupby(["Categoria_Insumo", "Nombre_Insumo", "Presentacion", "Contenido_Por_Unidad", "Unidad_Medida"], as_index=False).agg(Saldo_Total=("Saldo_Num", "sum"), Valor_Total_Stock=("Valor_Fila", "sum"))
        res["Unidades / Bultos"] = (res["Saldo_Total"] / res["Contenido_Por_Unidad"].replace(0, 1)).round(2)
        cols_v = ["Categoria_Insumo", "Nombre_Insumo", "Presentacion", "Contenido_Por_Unidad", "Saldo_Total", "Unidad_Medida", "Unidades / Bultos"]
        if es_admin:
            res["Costo_Ponderado ($)"] = np.where(res["Saldo_Total"] > 0, (res["Valor_Total_Stock"] / res["Saldo_Total"]).round(2), 0.0)
            res["Valor_Total_Stock"] = res["Valor_Total_Stock"].round(0)
            cols_v += ["Costo_Ponderado ($)", "Valor_Total_Stock"]
        st.dataframe(res[cols_v], use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 8: SANIDAD Y MORTALIDAD
# ==============================================================================
elif menu == "💉 Sanidad y Mortalidad":
    st.markdown('<div class="main-header">💉 Sanidad, Botiquín y Control de Mortalidad</div>', unsafe_allow_html=True)
    rep_vivos = opciones_limpias(reproductores_activos_df["ID_Animal"])
    lotes_ids = opciones_limpias(lotes_activos["ID_Lote"])
    destinos = lotes_ids + rep_vivos
    meds_disp = df_bodega[(df_bodega["Categoria_Insumo"].astype(str).str.strip() != "Concentrado") & (to_num(df_bodega["Saldo_Disponible"]) > 0)].copy()

    if not destinos:
        st.info("No hay lotes ni reproductores activos.")
    else:
        c1, c2 = st.columns(2)
        dest_san = c1.selectbox("Lote o Reproductor Activo", destinos)
        cat_san = c2.selectbox("Tipo de Evento", ["Tratamiento / Enfermedad", "Vacunación Preventiva", "Mortalidad (Baja)"])
        f_san = c1.date_input("Fecha del evento", value=hoy, max_value=hoy, key="f_san")
        sintoma = c2.text_input("Detalle / Síntoma / Causa", placeholder="Ej: Tos respiratoria / Muerte súbita")
        es_lote = dest_san in lotes_ids

        usar_bot, med_nombre, unidad_ap, cant_ap, costo_san, plan_med, n_muertos = False, "Ninguno", "", 0.0, 0.0, [], 1
        if cat_san == "Mortalidad (Baja)":
            if es_lote:
                cant_lote = int(num(lotes_activos[mk(lotes_activos, "ID_Lote", dest_san)].iloc[0]["Cant_Actual"]))
                n_muertos = c1.number_input("Animales muertos", min_value=1, max_value=max(cant_lote, 1), value=1)
            else:
                st.error(f"⚠️ **MORTALIDAD DE REPRODUCTOR ({dest_san}):** el animal pasará a estado **Muerta**, se cerrará su ciclo activo y saldrá del inventario.")
        else:
            if not meds_disp.empty:
                usar_bot = st.checkbox("💊 Descontar medicamento del Botiquín", value=True)
            if usar_bot:
                meds_disp["Clave_Med"] = (meds_disp["Nombre_Insumo"].astype(str).str.strip() + " | " + meds_disp["Presentacion"].astype(str).str.strip()
                                          + " | " + meds_disp["Contenido_Por_Unidad"].astype(str).str.strip() + " " + meds_disp["Unidad_Medida"].astype(str).str.strip())
                clave_med = c2.selectbox("Medicamento (Nombre | Presentación | Contenido)", opciones_limpias(meds_disp["Clave_Med"]))
                sub_m = meds_disp[meds_disp["Clave_Med"] == clave_med]
                med_nombre, med_pres = str(sub_m.iloc[0]["Nombre_Insumo"]).strip(), str(sub_m.iloc[0]["Presentacion"]).strip()
                unidad_ap, cat_med = str(sub_m.iloc[0]["Unidad_Medida"]).strip(), str(sub_m.iloc[0]["Categoria_Insumo"]).strip()
                cont_med, saldo_m = num(sub_m.iloc[0]["Contenido_Por_Unidad"]), float(to_num(sub_m["Saldo_Disponible"]).sum())
                cant_ap = c1.number_input(f"Cantidad Aplicada ({unidad_ap}) [Máx: {saldo_m:.2f}]", min_value=min(0.1, saldo_m), max_value=saldo_m, value=min(5.0, saldo_m), step=0.5)
                costo_san, plan_med, _ = calcular_fifo_bodega(df_bodega, cat_med, med_nombre, med_pres, unidad_ap, cant_ap, contenido_unidad=cont_med)
                if es_admin:
                    st.info(f"Costo FIFO a cargar: **${costo_san:,.0f}**")
            else:
                med_nombre = c2.text_input("Medicamento Aplicado (externo)", value="Ninguno")
                costo_san = c1.number_input("Costo del Tratamiento ($)", min_value=0.0, value=0.0, step=1000.0) if es_admin else 0.0

        dias_ret = c2.number_input("Días de Retiro (prohibición de venta)", min_value=0, max_value=60, value=0)
        f_fin_ret = (f_san + timedelta(days=int(dias_ret))).strftime("%Y-%m-%d") if dias_ret > 0 else ""

        if st.button("💾 Registrar Evento Sanitario"):
            pares = []
            det = {}
            if usar_bot and cant_ap > 0:
                aplicar_plan(df_bodega, plan_med)
                pares.append(("Bodega", df_bodega))
                det["plan"] = plan_a_json(plan_med)
            sid = generar_siguiente_id(df_sanidad, "ID_Sanidad", "SAN")
            det.update({"destino": dest_san, "es_lote": es_lote, "costo": costo_san})
            if cat_san == "Mortalidad (Baja)":
                det.update({"tipo": "mort_lote" if es_lote else "mort_rep", "n": int(n_muertos)})
            df_sanidad = pd.concat([df_sanidad, pd.DataFrame([{
                "Fecha": f_san.strftime("%Y-%m-%d"), "ID_Destino": dest_san, "Categoria": cat_san, "Detalle_Sintoma": sintoma, "Medicamento": med_nombre,
                "Cantidad_Aplicada": cant_ap, "Unidad_Medida": unidad_ap if usar_bot else "", "Costo": round(costo_san), "Dias_Retiro": dias_ret,
                "Fecha_Fin_Retiro": f_fin_ret, "Estado_Caso": "En Tratamiento" if dias_ret > 0 else "Cerrado", "ID_Sanidad": sid,
                "Registrado_Por": usuario_actual(), "Estado_Registro": "Vigente", "Detalle_Reversion": json.dumps(det)}])], ignore_index=True)
            pares.append(("Sanidad_Eventos", df_sanidad))
            if es_lote:
                if cat_san == "Mortalidad (Baja)":
                    m_l = mk(df_lotes, "ID_Lote", dest_san)
                    nuevo = max(int(num(df_lotes.loc[m_l, "Cant_Actual"].iloc[0])) - int(n_muertos), 0)
                    poner(df_lotes, "ID_Lote", dest_san, Cant_Actual=nuevo)
                    if nuevo == 0:
                        poner(df_lotes, "ID_Lote", dest_san, Estado="Cerrado (Sin Animales)")
                sumar(df_lotes, "ID_Lote", dest_san, "Costo_Sanidad", costo_san)
                pares.append(("Lotes_Engorde", df_lotes))
            else:
                if cat_san == "Mortalidad (Baja)":
                    poner(df_rep, "ID_Animal", dest_san, Estado="Muerta", Banda="N/A", Fecha_Ultimo_Cambio_Estado=f_san.strftime("%Y-%m-%d"),
                          Observaciones=f"Fallecida el {f_san.strftime('%Y-%m-%d')}: {sintoma}")
                    m_r = mk(df_repro, "ID_Cerda", dest_san) & df_repro["Estado_Prenez"].astype(str).str.strip().isin(ESTADOS_CICLO_ABIERTO)
                    if m_r.any():
                        df_repro.loc[m_r, "Estado_Prenez"] = "Muerte Madre"
                        pares.append(("Reproduccion", df_repro))
                else:
                    sumar(df_rep, "ID_Animal", dest_san, "Costo_Acumulado_Ciclo", costo_san)
                pares.append(("Reproductores", df_rep))
            guardar_hojas_seguro(pares, "Evento sanitario", f"{sid} {cat_san} {dest_san}")
            flash(f"Evento {sid} registrado e inventarios actualizados.")
            st.rerun()

    st.divider()
    st.subheader("Historial Sanitario y Mortalidad")
    st.dataframe(vista(df_sanidad, "Sanidad_Eventos"), use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 9: VENTAS (SOLO ADMIN)
# ==============================================================================
elif menu == "💰 Ventas (Marranos / Cuido)":
    st.markdown('<div class="main-header">💰 Registro de Ventas por Línea de Negocio</div>', unsafe_allow_html=True)
    linea_venta = st.selectbox("Línea de Ingreso:", ["🐖 Venta Cerdos Cebados (Pie / Canal)", "🌾 Venta Concentrado / Cuido (FIFO Exacto)",
                                                     "🐷 Venta Cerda de Descarte (Solo Elegibles)", "🍼 Venta Lechones Destetos"])
    f_venta = st.date_input("Fecha de la venta", value=hoy, max_value=hoy, key="f_venta")

    def verificar_retiro(id_obj):
        if sanidad_v.empty:
            return None
        for _, rs in sanidad_v[mk(sanidad_v, "ID_Destino", id_obj)].iterrows():
            fr = parse_fecha(rs.get("Fecha_Fin_Retiro", ""))
            if fr and fr >= f_venta:
                return f"Tiempo de retiro vigente hasta `{fr}` por `{rs['Medicamento']}`."
        return None

    if "Concentrado" in linea_venta:
        conc_v = df_bodega[(df_bodega["Categoria_Insumo"].astype(str).str.strip() == "Concentrado") & (to_num(df_bodega["Saldo_Disponible"]) > 0)].copy()
        if conc_v.empty:
            st.warning("No hay concentrado disponible en bodega.")
        else:
            c1, c2 = st.columns(2)
            conc_v["_K"] = (conc_v["Nombre_Insumo"].astype(str).str.strip() + " | " + conc_v["Presentacion"].astype(str).str.strip()
                            + " | " + conc_v["Contenido_Por_Unidad"].astype(str).str.strip() + " " + conc_v["Unidad_Medida"].astype(str).str.strip())
            clave_v = c1.selectbox("Concentrado a vender", opciones_limpias(conc_v["_K"]))
            sub_pv = conc_v[conc_v["_K"] == clave_v]
            prod_v, pres_v = str(sub_pv.iloc[0]["Nombre_Insumo"]).strip(), str(sub_pv.iloc[0]["Presentacion"]).strip()
            und_v, tam_b = str(sub_pv.iloc[0]["Unidad_Medida"]).strip(), max(num(sub_pv.iloc[0]["Contenido_Por_Unidad"]), 1.0)
            max_b = float(to_num(sub_pv["Saldo_Disponible"]).sum()) / tam_b
            bultos = c2.number_input("Cantidad de Bultos / Unidades", min_value=min(0.1, max_b), max_value=max_b, value=min(1.0, max_b), step=0.25)
            kilos = round(bultos * tam_b, 2)
            costo_fifo, plan_v, faltante_v = calcular_fifo_bodega(df_bodega, "Concentrado", prod_v, pres_v, und_v, kilos, contenido_unidad=tam_b)
            costo_bulto = costo_fifo / max(bultos, 0.0001)
            margen = c1.number_input("Margen Comercial (%)", min_value=0.0, max_value=100.0, value=float(MARGEN_CUIDO_DEFAULT), step=1.0)
            flete = c2.number_input("Costo Flete asumido ($)", min_value=0.0, value=0.0, step=5000.0)
            cliente = st.text_input("Cliente / Finca Destino", placeholder="Ej: Finca El Roble")
            precio_bulto = st.number_input("Precio de venta por bulto ($) — editable", min_value=0.0, value=float(round(costo_bulto * (1 + margen / 100.0))), step=500.0)
            ingreso = round(bultos * precio_bulto)
            utilidad = round(ingreso - costo_fifo - flete)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Costo FIFO / Bulto", f"${costo_bulto:,.0f}")
            m2.metric("Precio Venta / Bulto", f"${precio_bulto:,.0f}")
            m3.metric("Ingreso Bruto", f"${ingreso:,.0f}")
            m4.metric("Utilidad Neta", f"${utilidad:,.0f}")
            if st.button("💾 Confirmar Venta de Concentrado"):
                if faltante_v > 1e-4:
                    st.error("🚫 Saldo insuficiente.")
                else:
                    aplicar_plan(df_bodega, plan_v)
                    vid = generar_siguiente_id(df_ventas, "ID_Venta", "VTA")
                    df_ventas = pd.concat([df_ventas, pd.DataFrame([{
                        "Fecha": f_venta.strftime("%Y-%m-%d"), "Linea_Negocio": "Venta Concentrado / Cuido", "ID_Origen": prod_v,
                        "Modalidad": f"{bultos} {pres_v} ({tam_b:g} {und_v} c/u) | {cliente}", "Cantidad_Animales_O_Unidades": bultos,
                        "Peso_Pie_O_Kilos": kilos, "Peso_Carne_Canal_Kg": 0.0, "Costo_Sacrificio_O_Flete": flete, "Ingreso_Bruto": ingreso,
                        "Costo_Produccion_Asignado": round(costo_fifo), "Utilidad_Neta": utilidad, "ID_Venta": vid, "Registrado_Por": usuario_actual(),
                        "Estado_Registro": "Vigente", "Detalle_Reversion": json.dumps({"tipo": "cuido", "plan": plan_a_json(plan_v)})}])], ignore_index=True)
                    guardar_hojas_seguro([("Bodega", df_bodega), ("Ventas", df_ventas)], "Venta cuido", f"{vid} {prod_v} {kilos} kg ${ingreso:,.0f}")
                    flash(f"Venta {vid} registrada. Utilidad ${utilidad:,.0f}.")
                    st.rerun()

    elif "Descarte" in linea_venta:
        hem_eleg = hembras_activas_df[(hembras_activas_df["Estado"].astype(str).str.strip() == "Vacía")
                                      & (~hembras_activas_df["ID_Animal"].astype(str).str.strip().isin(cerdas_con_ciclo_abierto))] if not hembras_activas_df.empty else pd.DataFrame()
        lista_hd = opciones_limpias(hem_eleg["ID_Animal"]) if not hem_eleg.empty else []
        if not lista_hd:
            st.warning("⚠️ No hay cerdas **Vacías** elegibles (las Preñadas, Lactantes o Inseminadas están protegidas).")
        else:
            c1, c2 = st.columns(2)
            cerda_d = c1.selectbox("Cerda a Descartar (solo Vacías)", lista_hd)
            err_d = verificar_retiro(cerda_d)
            if err_d:
                st.error(f"🚫 BLOQUEO SANITARIO: {err_d}")
            peso_d = c2.number_input("Peso en Pie (kg)", min_value=80.0, max_value=350.0, value=190.0)
            precio_kg_d = c1.number_input("Precio Kilo Descarte ($)", min_value=0.0, value=6200.0, step=100.0)
            fila_d = hem_eleg[mk(hem_eleg, "ID_Animal", cerda_d)].iloc[0]
            costo_d = num(fila_d["Costo_Acumulado_Ciclo"])
            ing_d = peso_d * precio_kg_d
            c2.metric("Utilidad (ingreso − costo del ciclo actual)", f"${ing_d - costo_d:,.0f}")
            if st.button("💾 Confirmar Venta de Cerda Descarte", disabled=bool(err_d)):
                vid = generar_siguiente_id(df_ventas, "ID_Venta", "VTA")
                df_ventas = pd.concat([df_ventas, pd.DataFrame([{
                    "Fecha": f_venta.strftime("%Y-%m-%d"), "Linea_Negocio": "Venta Cerda Descarte", "ID_Origen": cerda_d, "Modalidad": "Descarte en Pie",
                    "Cantidad_Animales_O_Unidades": 1, "Peso_Pie_O_Kilos": peso_d, "Peso_Carne_Canal_Kg": 0.0, "Costo_Sacrificio_O_Flete": 0.0,
                    "Ingreso_Bruto": round(ing_d), "Costo_Produccion_Asignado": round(costo_d), "Utilidad_Neta": round(ing_d - costo_d), "ID_Venta": vid,
                    "Registrado_Por": usuario_actual(), "Estado_Registro": "Vigente",
                    "Detalle_Reversion": json.dumps({"tipo": "descarte", "id": cerda_d, "banda": str(fila_d["Banda"]), "obs": str(fila_d["Observaciones"])})}])], ignore_index=True)
                poner(df_rep, "ID_Animal", cerda_d, Estado="Descartada / Vendida", Banda="N/A", Fecha_Ultimo_Cambio_Estado=f_venta.strftime("%Y-%m-%d"),
                      Observaciones=f"Vendida por descarte el {f_venta.strftime('%Y-%m-%d')}")
                guardar_hojas_seguro([("Ventas", df_ventas), ("Reproductores", df_rep)], "Venta descarte", f"{vid} {cerda_d}")
                flash(f"Cerda {cerda_d} vendida y retirada del inventario activo.")
                st.rerun()

    else:
        es_desteto = "Lechones" in linea_venta
        base = lotes_activos[to_num(lotes_activos["Cant_Actual"]) > 0] if not lotes_activos.empty else pd.DataFrame()
        if es_desteto and not base.empty:
            base = base[base["Etapa"].astype(str).str.strip().isin(["Fase 0", "Fase 1"])]
        lista_lv = opciones_limpias(base["ID_Lote"]) if not base.empty else []
        if not lista_lv:
            st.info("No hay lotes elegibles para esta modalidad de venta.")
        else:
            lote_v = st.selectbox("Seleccionar Lote", lista_lv)
            fila_v = base[mk(base, "ID_Lote", lote_v)].iloc[0]
            err_l = verificar_retiro(lote_v)
            if err_l:
                st.error(f"🚫 BLOQUEO SANITARIO: {err_l}")
            cant_disp = int(num(fila_v["Cant_Actual"]))
            c_ini, c_ali, c_san = num(fila_v["Costo_Inicial_Lechones"]), num(fila_v["Costo_Alimento"]), num(fila_v["Costo_Sanidad"])
            c_tot = c_ini + c_ali + c_san
            peso_prom = num(fila_v["Peso_Prom_Actual_Kg"])
            c1, c2 = st.columns(2)
            if es_desteto:
                modalidad = "Lechón Desteto por Unidad"
                cant_v = c1.number_input("Cantidad de Lechones Vendidos", min_value=1, max_value=cant_disp, value=cant_disp)
                peso_pie = c2.number_input("Peso Total Vendido (kg)", min_value=1.0, value=float(max(cant_v * peso_prom, 1.0)))
                precio_und = c1.number_input("Precio por Lechón ($)", min_value=0.0, value=240000.0, step=5000.0)
                peso_canal, costo_sac, ingreso = 0.0, 0.0, cant_v * precio_und
            else:
                modalidad = c1.selectbox("Modalidad", ["En Pie (Cerdo entero en báscula)", "Beneficiado (Carne en canal por kilos)"])
                cant_v = c2.number_input("Cantidad de Cerdos Vendidos", min_value=1, max_value=cant_disp, value=cant_disp)
                peso_pie = c1.number_input("Peso Total en Pie Vendido (kg)", min_value=1.0, value=float(max(cant_v * peso_prom, 1.0)))
                if "En Pie" in modalidad:
                    precio_kg = c2.number_input("Precio por Kilo en Pie ($)", min_value=0.0, value=8500.0, step=100.0)
                    peso_canal, costo_sac, ingreso = 0.0, 0.0, peso_pie * precio_kg
                else:
                    rend = c2.number_input("Rendimiento en Canal (%)", min_value=50.0, max_value=90.0, value=78.0)
                    peso_canal = round(peso_pie * rend / 100.0, 2)
                    precio_canal = c1.number_input("Precio Kilo en Canal ($)", min_value=0.0, value=14500.0, step=100.0)
                    costo_sac = c2.number_input("Costo Sacrificio / Desposte / Transporte ($)", min_value=0.0, value=float(cant_v * 65000), step=5000.0)
                    ingreso = peso_canal * precio_canal
            ratio = cant_v / max(cant_disp, 1)
            costo_prop = c_tot * ratio
            utilidad = ingreso - costo_prop - costo_sac
            util_cerdo = utilidad / max(cant_v, 1)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Ingreso Bruto", f"${ingreso:,.0f}")
            m2.metric("Costo Prod. + Sacrificio", f"${costo_prop + costo_sac:,.0f}")
            m3.metric("Utilidad Neta", f"${utilidad:,.0f}")
            m4.metric("Utilidad / Cerdo", f"${util_cerdo:,.0f}", delta=f"{util_cerdo - META_UTIL_CERDO:+,.0f} vs meta")
            if st.button("💾 Confirmar Venta", disabled=bool(err_l)):
                completa = cant_v >= cant_disp
                d_ini, d_ali, d_san = (0, 0, 0) if completa else (round(c_ini * ratio), round(c_ali * ratio), round(c_san * ratio))
                vid = generar_siguiente_id(df_ventas, "ID_Venta", "VTA")
                df_ventas = pd.concat([df_ventas, pd.DataFrame([{
                    "Fecha": f_venta.strftime("%Y-%m-%d"), "Linea_Negocio": "Venta Lechones Destetos" if es_desteto else "Venta Cerdos Cebados", "ID_Origen": lote_v,
                    "Modalidad": modalidad, "Cantidad_Animales_O_Unidades": cant_v, "Peso_Pie_O_Kilos": peso_pie, "Peso_Carne_Canal_Kg": peso_canal,
                    "Costo_Sacrificio_O_Flete": costo_sac, "Ingreso_Bruto": round(ingreso), "Costo_Produccion_Asignado": round(costo_prop),
                    "Utilidad_Neta": round(utilidad), "ID_Venta": vid, "Registrado_Por": usuario_actual(), "Estado_Registro": "Vigente",
                    "Detalle_Reversion": json.dumps({"tipo": "lote", "lote": lote_v, "n": int(cant_v), "ini": d_ini, "ali": d_ali, "san": d_san})}])], ignore_index=True)
                if completa:
                    poner(df_lotes, "ID_Lote", lote_v, Cant_Actual=0, Estado="Vendido")
                else:
                    poner(df_lotes, "ID_Lote", lote_v, Cant_Actual=cant_disp - cant_v, Costo_Inicial_Lechones=round(c_ini - d_ini), Costo_Alimento=round(c_ali - d_ali), Costo_Sanidad=round(c_san - d_san))
                guardar_hojas_seguro([("Ventas", df_ventas), ("Lotes_Engorde", df_lotes)], "Venta de lote", f"{vid} {lote_v} {cant_v} cerdos ${ingreso:,.0f}")
                flash(f"Venta {vid} registrada y costos prorrateados.")
                st.rerun()

    st.divider()
    st.subheader("Historial General de Ventas")
    st.dataframe(vista(df_ventas, "Ventas"), use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 10: ANALÍTICA E INFORMES (SOLO ADMIN)
# ==============================================================================
elif menu == "📊 Analítica, Metas y Reportes":
    st.markdown('<div class="main-header">📊 Inteligencia Productiva e Informes Ejecutivos</div>', unsafe_allow_html=True)
    tab_a1, tab_a2, tab_a3 = st.tabs(["📈 Curva de Peso", "🧬 KPIs Reproductivos y Sanitarios", "📄 Reporte Ejecutivo (Word / PDF)"])

    partos_df = df_repro[to_num(df_repro["Nacidos_Vivos"]) > 0]
    total_partos = len(partos_df)
    prom_vivos = float(to_num(partos_df["Nacidos_Vivos"]).mean()) if total_partos else 0.0
    dest_df = df_repro[to_num(df_repro["Destetados_Reales"]) > 0]
    prom_dest = float(to_num(dest_df["Destetados_Reales"]).mean()) if not dest_df.empty else 0.0
    diag = df_repro[df_repro["Estado_Prenez"].astype(str).str.strip().isin(["Preñada", "Repitió Celo", "Aborto", "En Lactancia", "Destetada", "Muerte Madre"])]
    conf = diag[diag["Estado_Prenez"].astype(str).str.strip().isin(["Preñada", "Aborto", "En Lactancia", "Destetada", "Muerte Madre"])]
    tasa_prenez = (len(conf) / len(diag) * 100.0) if len(diag) else 0.0
    muertes_n = 0
    for _, s in sanidad_v[sanidad_v["Categoria"].astype(str).str.contains("Mortalidad", na=False)].iterrows():
        muertes_n += int(cargar_json(s.get("Detalle_Reversion", "")).get("n", 1))
    nacidos_tot = float(to_num(df_lotes["Cant_Inicial"]).sum())
    mort_pct = (muertes_n / nacidos_tot * 100.0) if nacidos_tot > 0 else 0.0
    tot_serv = len(df_repro)
    pct_retornos = (float((df_repro["Estado_Prenez"].astype(str).str.strip() == "Repitió Celo").sum()) / tot_serv * 100.0) if tot_serv else 0.0

    with tab_a1:
        dias_eje = [0, EDAD_DESTETE] + [f["edad_fin"] for f in PROGRAMA_FASES]
        peso_eje = [peso_esperado_por_edad(d, PESO_NAC, PESO_DEST_21D, EDAD_DESTETE, PROGRAMA_FASES) for d in dias_eje]
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=dias_eje, y=peso_eje, mode="lines+markers", name=f"Curva Objetivo ({PESO_META:.0f} kg)", line=dict(color="#1E8449", width=3, dash="dash")))
        for _, l in lotes_activos.iterrows():
            ev = evaluar_fase_lote(l, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
            p = num(l["Peso_Prom_Actual_Kg"])
            fig.add_trace(go.Scatter(x=[ev["edad_actual"]], y=[p], mode="markers+text", name=str(l["ID_Lote"]), text=[f"{l['ID_Lote']} ({p:.1f} kg)"], textposition="top center", marker=dict(size=14)))
        fig.update_layout(xaxis_title="Edad (días)", yaxis_title="Peso promedio (kg)", height=430)
        st.plotly_chart(fig, use_container_width=True)

    with tab_a2:
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("🐷 Partos Registrados", total_partos, delta=f"Prom. vivos: {prom_vivos:.1f}")
        k2.metric("🍼 Prom. Destetados", f"{prom_dest:.1f}")
        k3.metric("🎯 Preñez confirmada", f"{tasa_prenez:.1f}%", delta=f"Diagn.: {len(diag)} | Conf.: {len(conf)}")
        k4.metric("📉 Mortalidad (% lechones/cerdos)", f"{mort_pct:.1f}%", delta=f"{muertes_n} animales")
        st.metric("🔁 % Servicios con retorno a celo", f"{pct_retornos:.1f}%")

    with tab_a3:
        capex_tot = float(to_num(df_inv[df_inv["Tipo_Movimiento"] == "Inversión Infraestructura / Activos"]["Monto"]).sum())
        opex_tot = float(to_num(df_inv[df_inv["Tipo_Movimiento"] == "Gasto Fijo Operativo"]["Monto"]).sum())
        ing_tot = float(to_num(ventas_v["Ingreso_Bruto"]).sum())
        util_granja = float(to_num(ventas_v["Utilidad_Neta"]).sum()) - opex_tot

        def lat(s):
            return str(s).encode("latin-1", "replace").decode("latin-1")

        def generar_word():
            doc = Document()
            t = doc.add_heading("INFORME EJECUTIVO INTEGRAL - PORCIGESTIÓN PRO v4.1", 0)
            t.alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.add_paragraph(f"Fecha: {hoy.strftime('%d/%m/%Y')} | Escalón 1: {META_INTERMEDIA_MES}/mes | Meta final: {META_CERDOS_MES}/mes").alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.add_heading("1. Indicadores Reproductivos y Sanitarios", level=1)
            doc.add_paragraph(f"• Madres activas: {madres_activas_tot}\n• Partos: {total_partos} | Nacidos vivos prom.: {prom_vivos:.1f} | Destetados prom.: {prom_dest:.1f}\n"
                              f"• Preñez confirmada: {tasa_prenez:.1f}% ({len(conf)}/{len(diag)})\n• Mortalidad: {mort_pct:.1f}% ({muertes_n} animales)")
            doc.add_heading("2. Resumen Financiero", level=1)
            doc.add_paragraph(f"• CAPEX: ${capex_tot:,.0f}\n• OPEX: ${opex_tot:,.0f}\n• Ingresos brutos: ${ing_tot:,.0f}\n• Resultado (ventas − gastos fijos): ${util_granja:,.0f}\n"
                              f"• Margen promedio por cerdo: ${utilidad_prom_por_cerdo_hist:,.0f} (meta ${META_UTIL_CERDO:,.0f})\n• Ventas 30 días: {cerdos_vendidos_30d} cerdos")
            doc.add_heading("3. Lotes Activos", level=1)
            if not lotes_activos.empty:
                tb = doc.add_table(rows=1, cols=6)
                tb.style = "Table Grid"
                for i, h in enumerate(["Lote", "Fase", "Cerdos", "Peso Real", "Alimento Fase", "Costo Total"]):
                    tb.rows[0].cells[i].text = h
                for _, l in lotes_activos.iterrows():
                    ev = evaluar_fase_lote(l, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
                    ctot = num(l["Costo_Inicial_Lechones"]) + num(l["Costo_Alimento"]) + num(l["Costo_Sanidad"])
                    cells = tb.add_row().cells
                    for i, v in enumerate([str(l["ID_Lote"]), ev["fase_registrada"], str(int(num(l["Cant_Actual"]))), f"{num(l['Peso_Prom_Actual_Kg']):.1f} kg",
                                           f"{ev['kg_consumidos_fase']:.1f}/{ev['kg_meta_lote']:.1f} kg", f"${ctot:,.0f}"]):
                        cells[i].text = v
            bio = BytesIO()
            doc.save(bio)
            return bio.getvalue()

        def generar_pdf():
            pdf = FPDF()
            pdf.add_page()
            sig = dict(new_x=XPos.LMARGIN, new_y=YPos.NEXT)
            pdf.set_font("Helvetica", "B", 13)
            pdf.multi_cell(0, 8, lat("INFORME EJECUTIVO INTEGRAL - PORCIGESTION PRO v4.1"), align="C", **sig)
            pdf.set_font("Helvetica", "", 9)
            pdf.multi_cell(0, 6, lat(f"Fecha: {hoy.strftime('%d/%m/%Y')} | Escalon 1: {META_INTERMEDIA_MES}/mes | Meta final: {META_CERDOS_MES}/mes"), align="C", **sig)
            pdf.ln(4)
            secciones = [
                ("1. INDICADORES REPRODUCTIVOS Y SANITARIOS", [
                    f"- Madres activas: {madres_activas_tot} | Partos: {total_partos} | Nac. vivos prom.: {prom_vivos:.1f} | Destetados prom.: {prom_dest:.1f}",
                    f"- Preñez confirmada: {tasa_prenez:.1f}% ({len(conf)}/{len(diag)}) | Mortalidad: {mort_pct:.1f}% ({muertes_n} animales)"]),
                ("2. RESUMEN FINANCIERO", [
                    f"- CAPEX: ${capex_tot:,.0f} | OPEX: ${opex_tot:,.0f} | Ingresos: ${ing_tot:,.0f}",
                    f"- Resultado: ${util_granja:,.0f} | Margen/cerdo: ${utilidad_prom_por_cerdo_hist:,.0f} | Ventas 30d: {cerdos_vendidos_30d} cerdos"]),
            ]
            for titulo, lineas in secciones:
                pdf.set_font("Helvetica", "B", 10)
                pdf.multi_cell(0, 7, lat(titulo), **sig)
                pdf.set_font("Helvetica", "", 9)
                for ln in lineas:
                    pdf.multi_cell(0, 6, lat(ln), **sig)
                pdf.ln(3)
            pdf.set_font("Helvetica", "B", 10)
            pdf.multi_cell(0, 7, "3. LOTES ACTIVOS", **sig)
            pdf.set_font("Helvetica", "", 9)
            for _, l in lotes_activos.iterrows():
                ev = evaluar_fase_lote(l, consumo_v, hoy, EDAD_DESTETE, PESO_DEST_21D, PROGRAMA_FASES)
                pdf.multi_cell(0, 6, lat(f"{l['ID_Lote']} | {ev['fase_registrada']} ({ev['kg_consumidos_fase']:.1f}/{ev['kg_meta_lote']:.1f} kg) | {int(num(l['Cant_Actual']))} cerdos | {num(l['Peso_Prom_Actual_Kg']):.1f} kg"), **sig)
            return bytes(pdf.output())

        st.caption("Los informes se generan al pulsar el botón (así la app no se vuelve lenta).")
        if st.button("⚙️ Generar informes"):
            try:
                st.session_state["rep_word"] = generar_word()
                st.session_state["rep_pdf"] = generar_pdf()
            except Exception as e:
                st.error(f"No se pudo generar el informe: {e}")
        if "rep_word" in st.session_state:
            d1, d2 = st.columns(2)
            d1.download_button("📘 Descargar Word (.docx)", st.session_state["rep_word"], file_name=f"Reporte_PorciGestion_{hoy.strftime('%Y%m%d')}.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            d2.download_button("📕 Descargar PDF (.pdf)", st.session_state["rep_pdf"], file_name=f"Reporte_PorciGestion_{hoy.strftime('%Y%m%d')}.pdf",
                               mime="application/pdf", use_container_width=True)

# ==============================================================================
# MÓDULO 11: GESTIONAR CERDAS Y METAS (SOLO ADMIN)
# ==============================================================================
elif menu == "⚙️ Gestionar Cerdas y Metas":
    st.markdown('<div class="main-header">⚙️ Administración de Reproductores y Parámetros</div>', unsafe_allow_html=True)
    t_cfg1, t_cfg2 = st.tabs(["🎯 Metas y Parámetros", "🐷 Agregar / Gestionar Reproductores"])

    with t_cfg1:
        c1, c2, c3 = st.columns(3)
        n_interm = c1.number_input("Escalón 1 / Meta Intermedia (cerdos/mes)", min_value=2, max_value=200, value=int(META_INTERMEDIA_MES), step=2)
        n_final = c2.number_input("Meta Final Cerdos / Mes", min_value=4, max_value=500, value=int(META_CERDOS_MES), step=2)
        n_util = c3.number_input("Meta Utilidad Neta / Cerdo ($)", min_value=10000.0, max_value=2000000.0, value=float(META_UTIL_CERDO), step=10000.0)
        c4, c5, c6 = st.columns(3)
        n_margen = c4.number_input("Margen Venta Cuido (%)", min_value=0.0, max_value=100.0, value=float(MARGEN_CUIDO_DEFAULT), step=1.0)
        n_peso = c5.number_input("Peso Objetivo Finalización (kg)", min_value=70.0, max_value=150.0, value=float(PESO_META), step=1.0)
        n_dest = c6.number_input("Edad Destete (días)", min_value=18, max_value=35, value=int(EDAD_DESTETE), step=1)
        c7, c8, c9 = st.columns(3)
        n_int = c7.selectbox("Ritmo entre Bandas (días)", [14, 15, 21], index=[14, 15, 21].index(INTERVALO_BANDAS) if INTERVALO_BANDAS in [14, 15, 21] else 1)
        n_nb = c8.number_input("Número de Bandas", min_value=1, max_value=30, value=int(NUM_BANDAS))
        n_cupo = c9.number_input("Cupo Máx. Cerdas por Banda", min_value=1, max_value=10, value=int(CUPO_BANDA))
        c10, c11, c12 = st.columns(3)
        n_pnac = c10.number_input("Peso al nacer (kg)", min_value=0.5, max_value=3.0, value=float(PESO_NAC), step=0.1)
        n_pdest = c11.number_input("Peso al destete (kg)", min_value=3.0, max_value=12.0, value=float(PESO_DEST_21D), step=0.1)
        n_abiertos = c12.number_input("Alerta días abiertos", min_value=1, max_value=60, value=int(MAX_DIAS_ABIERTOS))
        c13, c14, c15, c16 = st.columns(4)
        n_smc = c13.number_input("Stock mín. concentrado (kg)", min_value=0.0, value=float(STOCK_MIN_CONC), step=10.0)
        n_smb = c14.number_input("Stock mín. botiquín (presentaciones)", min_value=0.0, value=float(STOCK_MIN_BOT), step=0.5)
        n_res = c15.number_input("Colchón mínimo de caja ($)", min_value=0.0, value=float(RESERVA_CAPITAL), step=500000.0)
        n_ia = c16.number_input("Costo IA por defecto ($)", min_value=0.0, value=float(COSTO_IA_DEFAULT), step=5000.0)
        if st.button("💾 Guardar Configuración"):
            valores = {"Peso_Meta_Kg": n_peso, "Edad_Destete_Dias": n_dest, "Peso_Nacimiento_Prom_Kg": n_pnac, "Peso_Destete_21d_Kg": n_pdest,
                       "Margen_Venta_Cuido_Pct": n_margen, "Meta_Cerdos_Mes": n_final, "Meta_Intermedia_Cerdos_Mes": n_interm, "Meta_Utilidad_Por_Cerdo": n_util,
                       "Intervalo_Bandas_Dias": n_int, "Numero_Bandas": n_nb, "Cupo_Max_Cerdas_Banda": n_cupo, "Alerta_Dias_Abiertos": n_abiertos,
                       "Stock_Min_Concentrado_Kg": n_smc, "Stock_Min_Botiquin_Presentaciones": n_smb, "Reserva_Capital_Trabajo": n_res, "Costo_Servicio_IA_Default": n_ia}
            desc = dict(zip(CONFIG_DEFAULT["Parametro"], CONFIG_DEFAULT["Descripcion"]))
            nueva = pd.DataFrame([{"Parametro": k, "Valor": str(v), "Descripcion": desc.get(k, "")} for k, v in valores.items()])
            guardar_hoja("Configuracion", nueva, "Configuración", "Parámetros actualizados")
            flash("Configuración guardada.")
            st.rerun()

    with t_cfg2:
        col_add, col_del = st.columns(2)
        with col_add:
            st.subheader("➕ Agregar Nuevo Reproductor")
            id_nuevo = st.text_input("ID Animal", placeholder="Ej: M-15")
            tipo_n = st.selectbox("Tipo", ["Hembra Madre", "Verraco Recelador (Estímulo Celo)"])
            raza_n = st.selectbox("Línea Genética / Raza", RAZAS_MARRANAS if "Hembra" in tipo_n else RAZAS_SEMEN)
            banda_n = st.selectbox("Banda Asignada", ["Sin Asignar"] + [f"Banda {i:02d}" for i in range(1, NUM_BANDAS + 1)])
            obs_n = st.text_input("Observaciones", value="Activa")
            if st.button("➕ Agregar Animal"):
                id_c = id_nuevo.strip()
                if not id_c or id_c in opciones_limpias(df_rep["ID_Animal"]):
                    st.error("ID vacío o ya existente.")
                else:
                    ocup = len(hembras_activas_df[hembras_activas_df["Banda"].astype(str).str.strip() == banda_n]) if not hembras_activas_df.empty else 0
                    if "Hembra" in tipo_n and banda_n != "Sin Asignar" and ocup >= CUPO_BANDA:
                        st.error(f"🚫 {banda_n} ya alcanzó el cupo ({CUPO_BANDA}). Usa 'Sin Asignar' y el Planificador.")
                    else:
                        df_rep = pd.concat([df_rep, pd.DataFrame([{
                            "ID_Animal": id_c, "Tipo": tipo_n, "Linea_Genetica": raza_n, "Banda": banda_n if "Hembra" in tipo_n else "N/A",
                            "Padre_ID": "Inseminación", "Madre_ID": "Externa", "Partos": 0, "Abortos": 0, "Repeticiones": 0,
                            "Estado": "Vacía" if "Hembra" in tipo_n else "Recelador Activo", "Racion_Diaria_Kg": 2.2, "Costo_Acumulado_Ciclo": 0.0,
                            "Fecha_Ultimo_Cambio_Estado": hoy.strftime("%Y-%m-%d"), "Observaciones": obs_n}])], ignore_index=True)
                        guardar_hoja("Reproductores", df_rep, "Alta reproductor", id_c)
                        flash(f"{id_c} agregado.")
                        st.rerun()
        with col_del:
            st.subheader("🗑️ Eliminar Reproductor (solo sin historial)")
            lista_del = opciones_limpias(df_rep["ID_Animal"])
            if lista_del:
                id_del = st.selectbox("Seleccionar Animal", lista_del)
                tiene_hist = id_del in opciones_limpias(df_repro["ID_Cerda"]) or id_del in opciones_limpias(df_lotes["Madre_Origen"]) or \
                    id_del in opciones_limpias(df_consumo["ID_Destino"]) or id_del in opciones_limpias(df_sanidad["ID_Destino"]) or id_del in opciones_limpias(df_ventas["ID_Origen"])
                if tiene_hist:
                    st.warning(f"🔒 **{id_del}** tiene historial. Para sacarlo del inventario registra **Mortalidad** o **Venta de Descarte**.")
                conf_del = st.checkbox("Confirmo eliminar este registro", key="conf_del")
                if st.button("🗑️ Eliminar Registro", disabled=tiene_hist or not conf_del):
                    df_rep = df_rep[~mk(df_rep, "ID_Animal", id_del)]
                    guardar_hoja("Reproductores", df_rep, "Baja de registro", id_del)
                    flash(f"{id_del} eliminado.")
                    st.rerun()
        st.divider()
        st.subheader("Tabla de Reproductores")
        st.dataframe(df_rep, use_container_width=True, hide_index=True)

# ==============================================================================
# MÓDULO 12: CORRECCIONES, RESPALDO Y AUDITORÍA (SOLO ADMIN)
# ==============================================================================
elif menu == "🛠️ Correcciones, Respaldo y Auditoría":
    st.markdown('<div class="main-header">🛠️ Correcciones, Respaldo y Auditoría</div>', unsafe_allow_html=True)
    tab_c1, tab_c2, tab_c3, tab_c4 = st.tabs(["↩️ Anular un registro", "✏️ Editor avanzado", "💾 Respaldo", "🕵️ Auditoría"])

    with tab_c1:
        st.caption("Anular deshace el efecto del registro (devuelve inventario, cantidades y costos) y lo marca como **Anulada** sin borrar el historial.")
        tipo_an = st.selectbox("¿Qué registro quieres anular?", ["Venta", "Consumo de alimento", "Evento sanitario"])
        hoja_an, df_an, col_id = {"Venta": ("Ventas", df_ventas, "ID_Venta"), "Consumo de alimento": ("Consumo_Alimento", df_consumo, "ID_Consumo"),
                                  "Evento sanitario": ("Sanidad_Eventos", df_sanidad, "ID_Sanidad")}[tipo_an]
        cand = vigentes(df_an)
        cand = cand[cand[col_id].astype(str).str.strip() != ""].tail(30).iloc[::-1]
        if cand.empty:
            st.info("No hay registros vigentes con ID (los registros antiguos sin ID no se pueden anular automáticamente).")
        else:
            def _resumen(r):
                if tipo_an == "Venta":
                    return f"{r[col_id]} | {r['Fecha']} | {r['Linea_Negocio']} | {r['ID_Origen']} | ${num(r['Ingreso_Bruto']):,.0f}"
                if tipo_an == "Consumo de alimento":
                    return f"{r[col_id]} | {r['Fecha']} | {r['ID_Destino']} | {r['Tipo_Concentrado']} | {num(r['Kilos_Servidos']):g} kg"
                return f"{r[col_id]} | {r['Fecha']} | {r['ID_Destino']} | {r['Categoria']} | {r['Medicamento']}"
            opciones = {_resumen(r): r[col_id] for _, r in cand.iterrows()}
            sel = st.selectbox("Registro (últimos 30)", list(opciones.keys()))
            id_an = opciones[sel]
            motivo = st.text_input("Motivo de la anulación (obligatorio)")
            conf_an = st.checkbox("Confirmo anular este registro")
            if st.button("↩️ Anular registro", disabled=not (conf_an and motivo.strip())):
                m_an = mk(df_an, col_id, id_an)
                fila = df_an[m_an].iloc[0]
                det = cargar_json(fila["Detalle_Reversion"])
                pares, error = [], ""
                if tipo_an == "Venta":
                    tp = det.get("tipo")
                    if tp == "cuido":
                        if not revertir_plan(df_bodega, det.get("plan", [])):
                            error = "No se encontró el lote de compra original en Bodega para devolver el inventario."
                        else:
                            pares.append(("Bodega", df_bodega))
                    elif tp == "lote":
                        m_l = mk(df_lotes, "ID_Lote", det.get("lote", ""))
                        if not m_l.any():
                            error = "El lote de esta venta ya no existe (¿fue fusionado?). Corrígelo en el Editor avanzado."
                        else:
                            lid = det["lote"]
                            sumar(df_lotes, "ID_Lote", lid, "Cant_Actual", det.get("n", 0))
                            for col, k in (("Costo_Inicial_Lechones", "ini"), ("Costo_Alimento", "ali"), ("Costo_Sanidad", "san")):
                                sumar(df_lotes, "ID_Lote", lid, col, det.get(k, 0))
                            poner(df_lotes, "ID_Lote", lid, Estado="Activo")
                            pares.append(("Lotes_Engorde", df_lotes))
                    elif tp == "descarte":
                        poner(df_rep, "ID_Animal", det.get("id", ""), Estado="Vacía", Banda=det.get("banda", "Sin Asignar") or "Sin Asignar",
                              Observaciones=det.get("obs", ""), Fecha_Ultimo_Cambio_Estado=hoy.strftime("%Y-%m-%d"))
                        pares.append(("Reproductores", df_rep))
                    else:
                        error = "Esta venta no tiene datos de reversión (registro antiguo). Usa el Editor avanzado."
                elif tipo_an == "Consumo de alimento":
                    if det.get("plan") is None:
                        error = "Registro sin datos de reversión (antiguo). Usa el Editor avanzado."
                    elif not revertir_plan(df_bodega, det["plan"]):
                        error = "No se encontró el lote de compra original en Bodega para devolver el alimento."
                    else:
                        pares.append(("Bodega", df_bodega))
                        if det.get("dest_tipo") == "Lote de Engorde":
                            sumar(df_lotes, "ID_Lote", det["destino"], "Kg_Alimento_Consumido", -float(det["kg"]))
                            sumar(df_lotes, "ID_Lote", det["destino"], "Costo_Alimento", -float(det["costo"]))
                            pares.append(("Lotes_Engorde", df_lotes))
                        elif det.get("dest_tipo") == "Cerda Madre / Verraco":
                            sumar(df_rep, "ID_Animal", det["destino"], "Costo_Acumulado_Ciclo", -float(det["costo"]))
                            pares.append(("Reproductores", df_rep))
                else:
                    tp = det.get("tipo", "")
                    if tp == "mort_rep":
                        error = "La mortalidad de un reproductor no se anula automáticamente: reactívalo en el Editor avanzado (Reproductores y Reproduccion)."
                    elif not det:
                        error = "Registro sin datos de reversión (antiguo). Usa el Editor avanzado."
                    else:
                        if det.get("plan"):
                            if not revertir_plan(df_bodega, det["plan"]):
                                error = "No se encontró el lote original en Bodega para devolver el medicamento."
                            else:
                                pares.append(("Bodega", df_bodega))
                        if not error:
                            if det.get("es_lote"):
                                if tp == "mort_lote":
                                    sumar(df_lotes, "ID_Lote", det["destino"], "Cant_Actual", int(det.get("n", 1)))
                                    if str(df_lotes.loc[mk(df_lotes, "ID_Lote", det["destino"]), "Estado"].iloc[0]).startswith("Cerrado"):
                                        poner(df_lotes, "ID_Lote", det["destino"], Estado="Activo")
                                sumar(df_lotes, "ID_Lote", det["destino"], "Costo_Sanidad", -float(det.get("costo", 0)))
                                pares.append(("Lotes_Engorde", df_lotes))
                            elif det.get("destino") not in (None, "BOTIQUIN"):
                                sumar(df_rep, "ID_Animal", det["destino"], "Costo_Acumulado_Ciclo", -float(det.get("costo", 0)))
                                pares.append(("Reproductores", df_rep))
                if error:
                    st.error(error)
                else:
                    df_an.loc[m_an, "Estado_Registro"] = "Anulada"
                    df_an.loc[m_an, "Detalle_Reversion"] = str(fila["Detalle_Reversion"])
                    pares.append((hoja_an, df_an))
                    vistos, unicos = set(), []
                    for h, d in pares:
                        if h not in vistos:
                            vistos.add(h)
                            unicos.append((h, d))
                    guardar_hojas_seguro(unicos, "Anulación", f"{id_an} ({tipo_an}): {motivo.strip()}")
                    flash(f"Registro {id_an} anulado y efectos revertidos.")
                    st.rerun()

    with tab_c2:
        st.warning("⚠️ Edita datos directamente. Úsalo solo para corregir errores puntuales. Se verifica que nadie más haya modificado la hoja y se guarda en auditoría.")
        hoja_ed = st.selectbox("Hoja a editar", ["Reproductores", "Reproduccion", "Lotes_Engorde", "Bodega", "Inversiones_Gastos", "Consumo_Alimento", "Sanidad_Eventos", "Ventas"])
        df_fuente = datos[hoja_ed].copy()
        editado = st.data_editor(df_fuente, num_rows="dynamic", use_container_width=True, key=f"ed_{hoja_ed}")
        motivo_ed = st.text_input("Motivo de la edición (obligatorio)", key="mot_ed")
        conf_ed = st.checkbox("Confirmo que revisé los cambios", key="conf_ed")
        if st.button("💾 Guardar cambios de la hoja", disabled=not (conf_ed and motivo_ed.strip())):
            guardar_hoja(hoja_ed, editado, "Edición manual", f"{hoja_ed}: {motivo_ed.strip()}")
            flash(f"Hoja {hoja_ed} actualizada.")
            st.rerun()

    with tab_c3:
        st.caption("Descarga una copia completa (un CSV por hoja, dentro de un ZIP). Hazlo al menos una vez por semana y guárdalo fuera de la app.")
        if st.button("📦 Preparar respaldo"):
            buf = BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                for h, d in datos.items():
                    z.writestr(f"{h}.csv", d.to_csv(index=False))
            st.session_state["backup_zip"] = buf.getvalue()
        if "backup_zip" in st.session_state:
            st.download_button("⬇️ Descargar respaldo (.zip)", st.session_state["backup_zip"], file_name=f"Respaldo_PorciGestion_{ahora().strftime('%Y%m%d_%H%M')}.zip", mime="application/zip")

    with tab_c4:
        st.caption("Últimas operaciones registradas (quién, cuándo y qué).")
        st.dataframe(df_aud.iloc[::-1].head(300), use_container_width=True, hide_index=True)