from __future__ import annotations

import hashlib
import io

import pandas as pd
import streamlit as st

from services.trazabilidad.reader import obtener_hojas, obtener_columnas, leer_trazabilidad_completa
from services.programas.loader import (
    obtener_hojas_programa,
    obtener_columnas_por_hoja,
    leer_hoja_programa_columnas,
    detectar_col_curp,
)
from services.beneficiarios.matcher import procesar_programa_columnas, mascara_curp_valida
from services.apoyos.manager import recalcular_total_apoyos, reordenar_columnas, obtener_columnas_apoyos
from services.export.exporter import generar_excel
from services.utils.column_detector import detectar_columna, es_columna_apoyo

st.set_page_config(page_title="Sistema de Trazabilidad", layout="wide")
st.title("Sistema de Trazabilidad de Beneficiarios")


def init_state():
    defaults = {
        "configuracion_guardada": False,
        "columnas_maestras": [],
        "columnas_apoyos": [],
        "col_curp_traz": None,
        "hoja_trazabilidad": None,
        "df_trazabilidad": None,
        "hojas_trazabilidad": None,
        "trazabilidad_analizada": False,
        "programas_cargados": [],
        "programa_pendiente": None,
        "archivos_programa_hashes": set(),
        "archivos_procesados_hashes": set(),
        "uploader_key": 0,
        "resultado_procesado": False,
        "excel_generado": None,
        "resumen_ultimo_proceso": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


init_state()


def hash_bytes(contenido: bytes) -> str:
    return hashlib.sha256(contenido).hexdigest()


def reset_resultado():
    st.session_state.resultado_procesado = False
    st.session_state.excel_generado = None
    st.session_state.resumen_ultimo_proceso = None


def opciones_con_vacio(columnas: list[str]) -> list[str]:
    return ["No usar"] + list(columnas)


def indice_default(opciones: list[str], valor: str | None) -> int:
    if valor in opciones:
        return opciones.index(valor)
    return 0


def limpiar_nombre_apoyo(nombre: object) -> str:
    nombre = "" if nombre is None else str(nombre).strip()
    nombre = " ".join(nombre.split())
    return nombre


def nombre_apoyo_sugerido(hoja: str, columna: str, total_seleccionadas: int) -> str:
    col_norm = str(columna).strip().upper()
    if total_seleccionadas == 1 and col_norm in {"SERVICIO", "PROGRAMA", "APOYO", "APOYOS", "BENEFICIO", "BENEFICIOS"}:
        return limpiar_nombre_apoyo(hoja)
    if total_seleccionadas == 1:
        return limpiar_nombre_apoyo(hoja)
    return limpiar_nombre_apoyo(f"{hoja} - {columna}")


def deduplicar_nombre(nombre: str, usados: set[str]) -> str:
    base = limpiar_nombre_apoyo(nombre) or "PROGRAMA"
    candidato = base
    i = 2
    while candidato in usados:
        candidato = f"{base} ({i})"
        i += 1
    usados.add(candidato)
    return candidato


def convertir_apoyos_a_si_no(df: pd.DataFrame, columnas_apoyos: list[str]) -> pd.DataFrame:
    vista = df.loc[:, ~pd.Index(df.columns).duplicated()].copy()
    for col in columnas_apoyos:
        if col not in vista.columns:
            continue
        vista[col] = vista[col].map(lambda x: "SI" if str(x).strip().upper() in ("1", "1.0", "SI", "SÍ", "TRUE", "T", "X") else "NO")
    return vista


# ─────────────────────────────────────────────
# 1. Trazabilidad maestra
# ─────────────────────────────────────────────
st.header("1. Trazabilidad maestra")

archivo_trazabilidad = st.file_uploader(
    "Seleccione el archivo de trazabilidad original (.xlsx)",
    type=["xlsx"],
    key="uploader_trazabilidad",
)

if archivo_trazabilidad is not None:
    st.success(f"Archivo cargado: {archivo_trazabilidad.name}")
    st.header("2. Configuración de trazabilidad")

    if not st.session_state.trazabilidad_analizada:
        if st.button("Analizar estructura", use_container_width=True):
            with st.spinner("Leyendo estructura de la trazabilidad..."):
                st.session_state.hojas_trazabilidad = obtener_hojas(archivo_trazabilidad)
                st.session_state.trazabilidad_analizada = True
            st.rerun()
    else:
        col1, col2 = st.columns([1, 2])
        with col1:
            hoja_sel = st.selectbox(
                "Hoja de trazabilidad",
                st.session_state.hojas_trazabilidad,
                key="hoja_traz_sel",
            )

        columnas_traz = obtener_columnas(archivo_trazabilidad, hoja_sel)
        curp_detectada = detectar_columna(columnas_traz, "CURP")
        opciones_curp = opciones_con_vacio(columnas_traz)

        with col2:
            col_curp_manual = st.selectbox(
                "Columna CURP de la trazabilidad",
                opciones_curp,
                index=indice_default(opciones_curp, curp_detectada),
                key="curp_traz_manual",
            )

        columnas_datos_sugeridas = [c for c in columnas_traz if c != "TOTAL_APOYOS" and not es_columna_apoyo(c)]
        if curp_detectada and curp_detectada not in columnas_datos_sugeridas:
            columnas_datos_sugeridas.insert(0, curp_detectada)

        st.subheader("Columnas maestras")
        st.caption("Seleccione las columnas principales del beneficiario. La columna CURP es obligatoria.")

        default_maestras = columnas_datos_sugeridas if columnas_datos_sugeridas else columnas_traz
        columnas_maestras = st.multiselect(
            "Columnas maestras",
            columnas_traz,
            default=default_maestras,
            key="sel_maestras",
        )

        if col_curp_manual != "No usar" and col_curp_manual not in columnas_maestras:
            st.info("La columna CURP seleccionada se agregará automáticamente a las columnas maestras.")

        columnas_apoyos_detectadas = [
            c for c in columnas_traz
            if c not in columnas_maestras and c != "TOTAL_APOYOS"
        ]
        if columnas_apoyos_detectadas:
            with st.expander(f"Columnas existentes que se tratarán como apoyos ({len(columnas_apoyos_detectadas)})"):
                st.write(columnas_apoyos_detectadas)

        st.divider()

        if col_curp_manual == "No usar":
            st.error("Debe seleccionar una columna CURP para continuar.")
        elif not columnas_maestras:
            st.warning("Debe seleccionar al menos una columna maestra.")
        else:
            if col_curp_manual not in columnas_maestras:
                columnas_maestras_final = [col_curp_manual] + columnas_maestras
            else:
                columnas_maestras_final = columnas_maestras

            st.success(f"CURP configurada: {col_curp_manual}")

            if st.button("Guardar configuración y cargar trazabilidad", use_container_width=True):
                bar = st.progress(0, text="Preparando carga de trazabilidad...")
                cap = st.empty()

                def upd(pct, msg):
                    bar.progress(int(pct), text=msg)
                    cap.caption(msg)

                df = leer_trazabilidad_completa(archivo_trazabilidad, hoja_sel, progress_callback=upd)
                bar.empty()
                cap.empty()

                if col_curp_manual not in df.columns:
                    st.error("La columna CURP configurada no existe en el archivo cargado.")
                    st.stop()

                df = df[df[col_curp_manual].notna()].copy()
                df = df[mascara_curp_valida(df[col_curp_manual])].copy()
                df = df.drop_duplicates(subset=[col_curp_manual], keep="first")

                columnas_apoyos_iniciales = [
                    c for c in df.columns
                    if c not in columnas_maestras_final and c != "TOTAL_APOYOS"
                ]
                df = recalcular_total_apoyos(df, columnas_maestras_final, columnas_apoyos_iniciales)

                st.session_state.df_trazabilidad = df
                st.session_state.columnas_maestras = columnas_maestras_final
                st.session_state.columnas_apoyos = columnas_apoyos_iniciales
                st.session_state.col_curp_traz = col_curp_manual
                st.session_state.hoja_trazabilidad = hoja_sel
                st.session_state.configuracion_guardada = True
                st.session_state.programas_cargados = []
                st.session_state.archivos_programa_hashes = set()
                st.session_state.archivos_procesados_hashes = set()
                reset_resultado()

                st.success(
                    f"Trazabilidad cargada: {len(df):,} registros | {len(df.columns)} columnas"
                )
                st.rerun()

# ─────────────────────────────────────────────
# 3. Programas
# ─────────────────────────────────────────────
st.divider()
st.header("3. Carga de programas")

if not st.session_state.configuracion_guardada:
    st.info("Primero cargue y configure la trazabilidad original.")
else:
    df_base = st.session_state.df_trazabilidad
    c1, c2, c3 = st.columns(3)
    c1.metric("Registros cargados", f"{len(df_base):,}")
    c2.metric("Columnas maestras", len(st.session_state.columnas_maestras))
    c3.metric("Apoyos actuales", len(st.session_state.columnas_apoyos))

    archivo_programa = st.file_uploader(
        "Cargar archivo de programas (.xlsx)",
        type=["xlsx"],
        key=f"uploader_programa_{st.session_state.uploader_key}",
    )

    if archivo_programa is not None:
        contenido = archivo_programa.read()
        archivo_hash = hash_bytes(contenido)
        nombre_archivo = archivo_programa.name

        if archivo_hash in st.session_state.archivos_programa_hashes or archivo_hash in st.session_state.archivos_procesados_hashes:
            st.warning("Este archivo ya fue agregado o procesado. No se volverá a cargar para evitar duplicados.")
        else:
            if (
                st.session_state.programa_pendiente is None
                or st.session_state.programa_pendiente.get("hash") != archivo_hash
            ):
                with st.spinner("Leyendo hojas y columnas del archivo de programas..."):
                    hojas = obtener_hojas_programa(io.BytesIO(contenido))
                    columnas_por_hoja = obtener_columnas_por_hoja(io.BytesIO(contenido), hojas)
                st.session_state.programa_pendiente = {
                    "nombre": nombre_archivo,
                    "hash": archivo_hash,
                    "bytes": contenido,
                    "hojas": hojas,
                    "columnas_por_hoja": columnas_por_hoja,
                }

            pend = st.session_state.programa_pendiente
            st.subheader(f"Configurar archivo: {pend['nombre']}")

            hojas_sugeridas = [
                h for h in pend["hojas"]
                if str(h).strip().upper() not in {"COMPLETO", "RESUMEN", "TOTAL", "TOTALES"}
            ]
            hojas_sel = st.multiselect(
                "Hojas/programas a procesar",
                pend["hojas"],
                default=hojas_sugeridas,
                key=f"hojas_sel_{pend['hash']}",
            )

            configuracion_hojas = {}
            total_columnas_programa = 0
            nombres_usados = set(st.session_state.columnas_apoyos)

            st.info(
                "Cada hoja seleccionada se tomará como un programa independiente. "
                "El sistema cruzará por CURP contra la trazabilidad original: si la CURP existe, actualiza esa fila; "
                "si no existe, la agrega al final y completa las columnas maestras disponibles desde el archivo del programa. "
                "No debe seleccionar la columna SERVICIO como programa: el nombre del programa será el nombre de la hoja."
            )

            for hoja in hojas_sel:
                columnas = pend["columnas_por_hoja"].get(hoja, [])
                curp_auto = detectar_col_curp(columnas)
                opciones = opciones_con_vacio(columnas)

                with st.expander(f"Programa / hoja: {hoja}", expanded=True):
                    st.caption(
                        "Esta hoja completa representa un programa. "
                        "Si una CURP aparece en esta hoja, esa persona quedará con SI en la columna del programa."
                    )

                    nombre_programa_usuario = st.text_input(
                        f"Nombre del programa que se agregará a la trazabilidad para la hoja {hoja}",
                        value=limpiar_nombre_apoyo(hoja),
                        key=f"nombre_programa_{pend['hash']}_{hoja}",
                    )
                    nombre_programa = deduplicar_nombre(nombre_programa_usuario, nombres_usados)
                    if nombre_programa != limpiar_nombre_apoyo(nombre_programa_usuario):
                        st.caption(f"Nombre ajustado para evitar duplicados: {nombre_programa}")

                    col_curp_prog = st.selectbox(
                        f"Columna CURP en el programa {hoja}",
                        opciones,
                        index=indice_default(opciones, curp_auto),
                        key=f"curp_{pend['hash']}_{hoja}",
                    )

                    with st.expander(f"Columnas disponibles en {hoja}", expanded=False):
                        st.write(columnas)

                    st.caption("Mapeo de columnas maestras. Se usa para completar beneficiarios nuevos y para completar campos vacíos sin sobrescribir datos originales.")
                    mapeo_maestras = {}
                    with st.expander(f"Mapeo de datos maestros para {hoja}", expanded=False):
                        for col_maestra in st.session_state.columnas_maestras:
                            if col_maestra == st.session_state.col_curp_traz:
                                continue
                            detectada = detectar_columna(columnas, col_maestra)
                            valor = st.selectbox(
                                f"{col_maestra}",
                                opciones_con_vacio(columnas),
                                index=indice_default(opciones_con_vacio(columnas), detectada),
                                key=f"map_{pend['hash']}_{hoja}_{col_maestra}",
                            )
                            if valor != "No usar":
                                mapeo_maestras[col_maestra] = valor

                    if col_curp_prog != "No usar" and nombre_programa:
                        configuracion_hojas[hoja] = {
                            "col_curp": col_curp_prog,
                            "nombre_programa": nombre_programa,
                            "programas_apoyo": [
                                {
                                    "columna_origen": col_curp_prog,
                                    "nombre_apoyo": nombre_programa,
                                    "por_presencia": True,
                                }
                            ],
                            "columnas_programas": [nombre_programa],
                            "mapeo_maestras": mapeo_maestras,
                        }
                        total_columnas_programa += 1

            col_a, col_b = st.columns([1, 1])
            with col_a:
                if st.button("Agregar archivo configurado", use_container_width=True):
                    if not hojas_sel:
                        st.error("Seleccione al menos una hoja.")
                    elif not configuracion_hojas:
                        st.error("Debe seleccionar la columna CURP en al menos una hoja/programa.")
                    else:
                        st.session_state.programas_cargados.append({
                            "nombre": pend["nombre"],
                            "hash": pend["hash"],
                            "bytes": pend["bytes"],
                            "configuracion_hojas": configuracion_hojas,
                        })
                        st.session_state.archivos_programa_hashes.add(pend["hash"])
                        st.session_state.programa_pendiente = None
                        st.session_state.uploader_key += 1
                        reset_resultado()
                        st.success(f"Archivo agregado con {total_columnas_programa} programa(s).")
                        st.rerun()

            with col_b:
                if st.button("Cancelar carga", use_container_width=True):
                    st.session_state.programa_pendiente = None
                    st.session_state.uploader_key += 1
                    st.rerun()

    if st.session_state.programas_cargados:
        st.subheader(f"Archivos en cola ({len(st.session_state.programas_cargados)})")
        for i, prog in enumerate(st.session_state.programas_cargados):
            detalles = []
            for hoja, cfg in prog["configuracion_hojas"].items():
                nombre_prog = cfg.get("nombre_programa") or ", ".join(cfg.get("columnas_programas", []))
                detalles.append(f"{hoja} → {nombre_prog}")
            col_info, col_del = st.columns([5, 1])
            col_info.write(f"{prog['nombre']} — " + " | ".join(detalles))
            if col_del.button("Eliminar", key=f"del_prog_{i}"):
                st.session_state.archivos_programa_hashes.discard(prog["hash"])
                st.session_state.programas_cargados.pop(i)
                reset_resultado()
                st.rerun()

# ─────────────────────────────────────────────
# 4. Procesamiento
# ─────────────────────────────────────────────
st.divider()
st.header("4. Procesar, previsualizar y exportar")

if not st.session_state.configuracion_guardada:
    st.info("Complete la trazabilidad para continuar.")
elif not st.session_state.programas_cargados and not st.session_state.resultado_procesado:
    st.info("Agregue al menos un archivo de programas para procesar.")
else:
    if st.session_state.programas_cargados:
        total_hojas = sum(len(p["configuracion_hojas"]) for p in st.session_state.programas_cargados)
        total_programas = sum(
            len(cfg.get("programas_apoyo", cfg.get("columnas_programas", [])))
            for p in st.session_state.programas_cargados
            for cfg in p["configuracion_hojas"].values()
        )
        st.caption(f"Pendiente de procesar: {len(st.session_state.programas_cargados)} archivo(s), {total_programas} programa(s).")

        if st.button("Procesar programas y actualizar trazabilidad", type="primary", use_container_width=True):
            df_work = st.session_state.df_trazabilidad.copy()
            columnas_apoyos = list(st.session_state.columnas_apoyos)
            columnas_maestras = st.session_state.columnas_maestras
            col_curp_traz = st.session_state.col_curp_traz

            errores = []
            resumen_total = {"hojas": 0, "programas": 0, "nuevos": 0, "actualizados": 0, "ignorados": 0}
            tareas = []
            for prog in st.session_state.programas_cargados:
                for hoja, cfg in prog["configuracion_hojas"].items():
                    tareas.append((prog, hoja, cfg))

            bar = st.progress(0, text="Iniciando procesamiento...")
            estado = st.empty()

            for idx, (prog, hoja, cfg) in enumerate(tareas, start=1):
                pct_base = int((idx - 1) / max(len(tareas), 1) * 100)
                bar.progress(pct_base, text=f"Procesando {prog['nombre']} / {hoja}")
                estado.caption(f"Archivo {idx} de {len(tareas)}: {prog['nombre']} / {hoja}")

                try:
                    programas_apoyo = cfg.get("programas_apoyo") or [
                        {"columna_origen": c, "nombre_apoyo": c, "por_presencia": False}
                        for c in cfg.get("columnas_programas", [])
                    ]
                    columnas_origen_programas = [p["columna_origen"] for p in programas_apoyo]
                    columnas_necesarias = [cfg["col_curp"]] + columnas_origen_programas + list(cfg.get("mapeo_maestras", {}).values())
                    columnas_necesarias = list(dict.fromkeys([c for c in columnas_necesarias if c]))

                    def upd_hoja(pct, msg, idx=idx):
                        pct_total = int(((idx - 1) / max(len(tareas), 1)) * 100 + (pct / max(len(tareas), 1)))
                        bar.progress(min(pct_total, 99), text=msg)

                    df_prog = leer_hoja_programa_columnas(
                        io.BytesIO(prog["bytes"]),
                        hoja,
                        columnas_necesarias,
                        progress_callback=upd_hoja,
                    )

                    df_work, columnas_apoyos, resumen = procesar_programa_columnas(
                        df_traz=df_work,
                        col_curp_traz=col_curp_traz,
                        df_programa=df_prog,
                        col_curp_prog=cfg["col_curp"],
                        columnas_programa_apoyo=programas_apoyo,
                        columnas_maestras=columnas_maestras,
                        columnas_apoyos=columnas_apoyos,
                        mapeo_maestras=cfg.get("mapeo_maestras", {}),
                    )

                    resumen_total["hojas"] += 1
                    resumen_total["programas"] += len(programas_apoyo)
                    resumen_total["nuevos"] += resumen["nuevos"]
                    resumen_total["actualizados"] += resumen["actualizados"]
                    resumen_total["ignorados"] += resumen["ignorados"]

                except Exception as exc:
                    errores.append(f"{prog['nombre']} / {hoja}: {exc}")

            df_work = recalcular_total_apoyos(df_work, columnas_maestras, columnas_apoyos)
            df_work = reordenar_columnas(df_work, columnas_maestras, columnas_apoyos)

            st.session_state.df_trazabilidad = df_work
            st.session_state.columnas_apoyos = columnas_apoyos
            st.session_state.archivos_procesados_hashes.update({p["hash"] for p in st.session_state.programas_cargados})
            st.session_state.programas_cargados = []
            st.session_state.archivos_programa_hashes = set()
            st.session_state.resultado_procesado = True
            st.session_state.excel_generado = None
            st.session_state.resumen_ultimo_proceso = resumen_total
            st.session_state.uploader_key += 1

            bar.progress(100, text="Procesamiento finalizado")
            estado.empty()

            for err in errores:
                st.warning(err)

            st.success("Trazabilidad actualizada correctamente.")
            st.rerun()

    if st.session_state.resultado_procesado:
        resumen = st.session_state.resumen_ultimo_proceso or {}
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Registros finales", f"{len(st.session_state.df_trazabilidad):,}")
        c2.metric("Programas integrados", len(st.session_state.columnas_apoyos))
        c3.metric("Beneficiarios nuevos", f"{resumen.get('nuevos', 0):,}")
        c4.metric("CURP ignoradas", f"{resumen.get('ignorados', 0):,}")

        with st.expander("Vista previa de trazabilidad final", expanded=True):
            vista = st.session_state.df_trazabilidad.head(200).copy()
            cols_apoyos_vista = obtener_columnas_apoyos(vista, st.session_state.columnas_maestras, st.session_state.columnas_apoyos)
            vista = convertir_apoyos_a_si_no(vista, cols_apoyos_vista)
            st.dataframe(vista, use_container_width=True)

        col_gen, col_down = st.columns([1, 1])
        with col_gen:
            if st.button("Generar TRAZABILIDAD_FINAL.xlsx", use_container_width=True):
                bar_export = st.progress(0, text="Preparando exportación rápida...")
                estado_export = st.empty()

                def upd_export(pct, msg):
                    bar_export.progress(int(pct), text=msg)
                    estado_export.caption(msg)

                st.session_state.excel_generado = generar_excel(
                    st.session_state.df_trazabilidad,
                    st.session_state.columnas_maestras,
                    st.session_state.columnas_apoyos,
                    progress_callback=upd_export,
                    aplicar_formato=True,
                )
                bar_export.empty()
                estado_export.empty()
                st.success("Archivo generado. Ya puede descargarlo.")

        with col_down:
            if st.session_state.excel_generado is not None:
                st.download_button(
                    label="Descargar TRAZABILIDAD_FINAL.xlsx",
                    data=st.session_state.excel_generado,
                    file_name="TRAZABILIDAD_FINAL.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            else:
                st.info("Genere el Excel final para habilitar la descarga.")
