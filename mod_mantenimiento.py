"""
Módulo Mantenimiento: presupuesto vs ejecución · Flota y Equipo de transporte, Tecnomecánica/SOAT y Contenedores
"""
import traceback
from html import escape
from types import SimpleNamespace

import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import asignacion
import cargas
import datos
import estilo as E
import logica_m as L
import presupuestos as P
from ui import (EMPRESAS, MESES, MESES_L, a_db, a_excel, ahora, estilo_grafico, excel_hojas, exigir_admin, figura_ppto_ejec_empresas,
                insertar_por_lotes, selector_escenario, texto_periodo, titulo_tarjeta, version_elegida)

# Estado que dejó la prueba de octubre 2026 en `mtto_sispo_periodo` (aplicado sin conciliar con SAP). Ya no se puede generar: solo
# sirve para reconocer esos registros heredados, excluirlos de los cálculos y avisar que hay que revertirlos y volver a aplicar.
ESTADO_APLICACION_SIN_SAP_HEREDADA = "Prueba sin SAP"

TABLAS = """
CREATE TABLE IF NOT EXISTS mtto_placas(placa TEXT, numero_interno TEXT, tipo TEXT);
CREATE TABLE IF NOT EXISTS mtto_ppto(empresa TEXT, escenario TEXT, placa TEXT, numero_interno TEXT, tipo TEXT,
    concepto TEXT, orden INT, valor DOUBLE PRECISION, es_global INT, texto_original TEXT);
CREATE TABLE IF NOT EXISTS mtto_ppto_ts(empresa TEXT, placa TEXT, concepto TEXT, anio INT, mes INT,
    valor DOUBLE PRECISION, texto_original TEXT, version TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS mtto_clasif_manual(empresa TEXT, llave TEXT, concepto TEXT, texto_tipo TEXT, tercero TEXT,
    origen TEXT, usuario TEXT, fecha TEXT, placa TEXT);
CREATE TABLE IF NOT EXISTS mtto_clasif_log(empresa TEXT, fecha TEXT, usuario TEXT, llave TEXT, texto TEXT,
    valor DOUBLE PRECISION, concepto_antes TEXT, concepto_despues TEXT, placa_antes TEXT, placa_despues TEXT, accion TEXT,
    motivo TEXT);
CREATE TABLE IF NOT EXISTS mtto_excluidos(empresa TEXT, llave TEXT, fecha_mov TEXT, documento TEXT, tercero TEXT, texto TEXT,
    valor DOUBLE PRECISION, concepto TEXT, placa TEXT, motivo TEXT, usuario TEXT, fecha TEXT);
CREATE TABLE IF NOT EXISTS mtto_reglas(orden DOUBLE PRECISION, patron TEXT, proveedor TEXT, concepto TEXT,
    confianza TEXT, observacion TEXT, activa INT);
CREATE TABLE IF NOT EXISTS mtto_sispo_ref(codigo TEXT, articulo TEXT, concepto TEXT, usuario TEXT, fecha TEXT);
CREATE TABLE IF NOT EXISTS mtto_sispo_periodo(empresa TEXT, periodo INT, archivo TEXT, huella TEXT, huella_maestro TEXT,
    usuario TEXT, fecha TEXT, n_lineas INT, n_pendientes INT, valor_sispo DOUBLE PRECISION, valor_sap DOUBLE PRECISION,
    diferencia DOUBLE PRECISION, estado TEXT, n_reemplazados INT, generico TEXT, cuenta TEXT DEFAULT 'FLOTA Y EQUIPO DE TR');
CREATE TABLE IF NOT EXISTS mtto_sispo_lineas(empresa TEXT, periodo INT, id_kardex TEXT, bodega TEXT, fecha_mov TEXT, codigo TEXT,
    articulo TEXT, cantidad DOUBLE PRECISION, costo_unidad DOUBLE PRECISION, costo_sin_iva DOUBLE PRECISION,
    costo_con_iva DOUBLE PRECISION, centro_costo TEXT, cc_codigo TEXT, cc_nombre TEXT, cuenta_nombre TEXT, placa TEXT,
    placa_estado TEXT, concepto TEXT, concepto_estado TEXT, valor_sap DOUBLE PRECISION);
CREATE TABLE IF NOT EXISTS mtto_sispo_reemplazados(empresa TEXT, periodo INT, llave TEXT, fecha_mov TEXT, documento TEXT, cc TEXT,
    texto TEXT, valor DOUBLE PRECISION, gerencia TEXT, codigo TEXT, cuenta TEXT DEFAULT 'FLOTA Y EQUIPO DE TR',
    sub_rubro TEXT DEFAULT '', sub_rubro_sap TEXT DEFAULT '');
"""
# columnas agregadas a tablas que ya existían en versiones anteriores del módulo
MIGRACIONES = {"mtto_ppto_ts": {"version": "TEXT DEFAULT ''"},
               "mtto_sispo_ref": {"categoria": "TEXT DEFAULT ''", "bodega": "TEXT DEFAULT ''"},   # base maestra: Clasificación y Bodega
               "mtto_ppto": {"texto_original": "TEXT DEFAULT ''"}, "mtto_clasif_manual": {"placa": "TEXT DEFAULT ''"},
               "mtto_clasif_log": {"motivo": "TEXT DEFAULT ''"},
               # la reclasificación SISPO pasó de una cuenta (flota) a siete: lo ya aplicado queda como de la flota
               "mtto_sispo_periodo": {"cuenta": "TEXT DEFAULT 'FLOTA Y EQUIPO DE TR'"},
               "mtto_sispo_reemplazados": {"cuenta": "TEXT DEFAULT 'FLOTA Y EQUIPO DE TR'", "sub_rubro": "TEXT DEFAULT ''",
                                           "sub_rubro_sap": "TEXT DEFAULT ''"}}
ESTADOS = ["Sobre ejecutado", "Presupuesto agotado", "Dentro del presupuesto", "Sin presupuesto asignado",
           "Sin ejecución"]
TODAS = "Consolidado"                  # opción del selector de compañía
TODAS_PLACAS = "Todas las placas"      # opción del selector global de placa
MAX_MOV_ARBOL = 2500                   # por encima, el árbol no incrusta los movimientos (se ven en la tabla de auditoría)


# ================================================================== datos
def _asegurar_tablas(ctx):
    if not st.session_state.get("_mtto_tablas8"):
        ctx.con.crear_tablas(TABLAS)
        for tabla, cols in MIGRACIONES.items():
            existentes = ctx.con.columnas(tabla)
            for c, tipo in cols.items():
                if c not in existentes:
                    ctx.con.execute(f"ALTER TABLE {tabla} ADD COLUMN {c} {tipo}")
        for antes, ahora_ in P.ESCENARIO_ANTERIOR.items():             # «UPA 2026» pasó a llamarse «Presupuesto 8+4»
            ctx.con.execute("UPDATE mtto_ppto SET escenario=? WHERE escenario=?", (ahora_, antes))
        ctx.con.commit()
        st.session_state["_mtto_tablas7"] = True


def _base(ctx, empresa, anio, version):
    """Presupuesto (tabla presupuesto) y ejecución del año, con el mismo tratamiento que el módulo Presupuesto
    (homologación de sub-rubros) para que los totales coincidan."""
    leer = ctx.leer
    ppto = leer("SELECT * FROM presupuesto WHERE anio=? AND version=? AND empresa=?", (int(anio), version, empresa))
    cols_e = ", ".join(sorted(ctx.con.columnas("ejecucion") - {"raw"}))      # raw (fila original de SAP) pesa: se pide aparte
    ejec = leer(f"SELECT {cols_e} FROM ejecucion WHERE anio=? AND empresa=?", (int(anio), empresa))
    # Clase de coste OTROS con objeto «Staf Mantenimiento»: gasto del área que el presupuesto no trae en la flota. Se pasa al sub-rubro
    # «Flota y Equipo de transporte» (solo en esta pantalla; la base no se toca) y se marca para que `_rubro` los traiga aunque su
    # código de presupuesto sea otro o no tengan ninguno. Se detecta por las columnas de la base y, si así no aparece ninguno, por la
    # fila original de SAP (`raw`, filtrada en la consulta para no leerla completa).
    ids_staf = L.ids_staf_otros_ejec(leer, ejec, anio, empresa)
    ejec["_staf_otros"] = ejec["id"].isin(ids_staf).to_numpy() if len(ejec) and "id" in ejec else False
    sin_codigo = ejec["codigo"].fillna("") == ""
    ejec = ejec[~sin_codigo | ejec["_staf_otros"]].copy()               # sin código solo se conservan las OTROS/Staf (se pasan a Flota)
    ejec["rubro"] = ejec["codigo"].map(lambda c: cargas.rubro_de(c) if isinstance(c, str) and c else "")
    ejec["sub_rubro_sap"] = ejec["sub_rubro"]                       # nombre original, para rastrear
    if not ejec.empty:
        conc = ejec["codigo"].fillna("") == ""                       # estas no pasan por la homologación (no tienen código que homologar)
        h = datos.homologar(ejec[~conc].copy(), ppto, leer("SELECT * FROM homologacion"), version) if (~conc).any() else ejec[~conc]
        ejec = pd.concat([h, ejec[conc]], ignore_index=True) if conc.any() else h
        ejec["_staf_otros"] = ejec["id"].isin(ids_staf).to_numpy() if "id" in ejec else False
        if ejec["_staf_otros"].any():
            ejec.loc[ejec["_staf_otros"], "sub_rubro"] = L.SUBRUBRO_FLOTA
    else:
        ejec["_staf_otros"] = pd.Series(dtype=bool)
    ppto["_sub"] = ppto["sub_rubro"].fillna("").map(cargas.norm)
    ejec["_sub"] = ejec["sub_rubro"].fillna("").map(cargas.norm)
    return ppto, ejec


def _con_gerencia(df: pd.DataFrame, asig) -> pd.DataFrame:
    df = df.copy()
    df["gerencia"] = asignacion.columna(df, asig) if not df.empty else pd.Series(dtype=str)
    return df


def _solo_sub(df: pd.DataFrame, sub: str) -> pd.DataFrame:
    return df[df["_sub"] == cargas.norm(sub)]


def _universo(ejec: pd.DataFrame, asig) -> pd.DataFrame:
    """Movimientos que alimentan la pantalla: todo el sub-rubro «Flota y Equipo de transporte» MÁS los movimientos de
    SOAT o tecnomecánica (por su texto o cuenta) que estén en otro sub-rubro, porque el archivo de presupuesto de SOAT
    corresponde a otro rubro (3,7). Los traídos de fuera se marcan en `fuera_flota`. Ningún movimiento queda dos veces."""
    flota = _con_gerencia(_solo_sub(ejec, L.SUBRUBRO_FLOTA), asig).assign(fuera_flota=False)
    resto = ejec[ejec["_sub"] != cargas.norm(L.SUBRUBRO_FLOTA)]
    extra = _con_gerencia(resto[L.candidatos_ts(resto)], asig).assign(fuera_flota=True)
    return pd.concat([flota, extra], ignore_index=True)


def _datos_empresa(ctx, empresa: str, cfg: dict, asig) -> SimpleNamespace:
    """Todo lo de UNA compañía: presupuesto base, ejecución, presupuesto de flota y de Tecnomecánica/SOAT. Cada compañía se
    carga y se lee por separado; sus movimientos salen marcados con su compañía."""
    _asegurar_tablas(ctx)
    leer = ctx.leer
    version = P.version_para(leer, empresa, cfg["anio"], cfg.get("version"))
    ppto_base, ejec = _base(ctx, empresa, cfg["anio"], version)
    ppto = leer("SELECT empresa, placa, numero_interno, tipo, concepto, orden, valor, es_global, texto_original FROM mtto_ppto "
                "WHERE empresa=? AND escenario=?", (empresa, cfg["escenario"]))
    ts_mes = leer("SELECT empresa, placa, concepto, anio, mes, valor, texto_original, version FROM mtto_ppto_ts WHERE empresa=?", (empresa,))
    ts_mes, _ = P.filtrar_escenario(ts_mes, cfg)               # solo la versión elegida de 2026 (el Inicial 2027 no tiene versiones)
    ts_per = L.ts_periodo(ts_mes, cfg).assign(empresa=empresa)
    pool = _universo(ejec, asig).assign(empresa=empresa)
    return SimpleNamespace(empresa=empresa, ppto_base=ppto_base, ejec=ejec, ppto=ppto, ts_mes=ts_mes, ts_per=ts_per,
                           pool=pool, ppto_all=pd.concat([ppto, ts_per], ignore_index=True))


def _normalizar_llaves(df: pd.DataFrame) -> pd.DataFrame:
    """Las reasignaciones guardadas en versiones anteriores no llevaban la compañía en la llave. Se les agrega al leerlas,
    sin tocar la base: así siguen aplicando a su movimiento."""
    if df.empty or "llave" not in df or "empresa" not in df:
        return df
    d = df.copy()
    ll, em = d["llave"].fillna("").astype(str), d["empresa"].fillna("").astype(str)
    falta = (ll != "") & (em != "") & pd.Series([not l.startswith(e + "|") for l, e in zip(ll, em)], index=d.index)
    d.loc[falta, "llave"] = em[falta] + "|" + ll[falta]
    return d


def _pool_sap(datos_e: dict) -> pd.DataFrame:
    """Movimientos de SAP de las compañías, tal como están en la base, con su llave única. Se calcula sobre TODO el año: el sufijo
    #2 de un movimiento gemelo no cambia con el corte de mes."""
    todo = pd.concat([d.pool for d in datos_e.values()], ignore_index=True)
    todo["llave"] = L.llave_movimiento(todo)
    return todo


def _pool_salidas(datos_e: dict, asig) -> pd.DataFrame:
    """Movimientos genéricos «Salida de inventario…» de SAP de TODAS las cuentas y rubros de la compañía-año (no solo la flota), con su
    llave y su gerencia. Es de donde la reclasificación toma lo que SISPO viene a reemplazar; solo se arma para el administrador."""
    partes = []
    for e, d in datos_e.items():
        x = d.ejec
        if x.empty:
            continue
        x = x[x["texto"].fillna("").astype(str).str.upper().str.contains("SALIDA", regex=False)]      # filtro barato antes de normalizar
        x = x[x["texto"].map(L.norm_texto).str.contains(L.SISPO_GENERICO, regex=False)]
        if len(x):
            partes.append(_con_gerencia(x, asig).assign(empresa=e, fuera_flota=False))
    if not partes:
        return pd.DataFrame(columns=["empresa", "anio", "mes", "texto", "valor", "llave", "fuera_flota"])
    todo = pd.concat(partes, ignore_index=True)
    todo["llave"] = L.llave_movimiento(todo)
    return todo


def _sispo_filas(lin: pd.DataFrame, rep: pd.DataFrame, solo_gerencia: str | None) -> pd.DataFrame:
    """Líneas de SISPO ya aplicadas, convertidas a movimientos de la misma forma que los de SAP (construcción central en
    `L.sispo_a_movimientos`: el valor queda con el signo de SAP y código, sub-rubro y gerencia salen de lo que reemplazan). Aquí solo
    se completan las columnas propias de esta pantalla y se respeta quién puede ver qué."""
    n = L.sispo_a_movimientos(lin, rep)
    if n.empty:
        return n
    n["_sub"] = n["sub_rubro"].map(cargas.norm)
    n["rubro"] = n["codigo"].map(cargas.rubro_de)
    if solo_gerencia is not None:
        n = n[n["gerencia"] == solo_gerencia]
    n["llave"] = L.llave_movimiento(n)
    return n.reset_index(drop=True)


def _movimientos_maestro(datos_e: dict, cfg: dict, hasta_mes: int, oficial: pd.DataFrame, reglas, manual, catalogo,
                         tipos: dict, excluidos: pd.DataFrame, pool_sap: pd.DataFrame | None = None, sispo=None,
                         solo_gerencia: str | None = None):
    """UNA sola base de movimientos para toda la pantalla, con ambas compañías: placa, llave única, concepto, ámbito.
    Devuelve (todos, vigentes, excluidos): `vigentes` es lo que alimenta cálculos y Excel; los excluidos (eliminados por
    el usuario) quedan fuera por su llave, también en cargas posteriores.
    `sispo` = (líneas aplicadas, movimientos de SAP reemplazados): los movimientos genéricos de SAP salen y entran, en su lugar,
    las líneas de SISPO con su placa y su concepto de la base maestra (los cambios manuales siguen mandando)."""
    m0 = cfg.get("desde", cfg["meses"][0])
    todo = pool_sap if pool_sap is not None else _pool_sap(datos_e)
    if sispo is not None and len(sispo[0]):
        todo = todo[~todo["llave"].isin(set(sispo[1]["llave"]))]
        nuevos = _sispo_filas(sispo[0], sispo[1], solo_gerencia)
        if len(nuevos):
            if pd.api.types.is_datetime64_any_dtype(todo["fecha"]) if len(todo) else False:
                nuevos["fecha"] = pd.to_datetime(nuevos["fecha"], errors="coerce")
            todo = pd.concat([todo, nuevos], ignore_index=True)
    mov = todo[(todo["mes"] >= m0) & (todo["mes"] <= hasta_mes)].reset_index(drop=True)
    mov = L.asignar_placas(mov, oficial["placa"].tolist(), oficial[["placa", "numero_interno"]] if "numero_interno" in oficial else None)
    es_s = mov["sispo"].fillna(False).astype(bool) if "sispo" in mov else pd.Series(False, index=mov.index)
    if es_s.any():                                      # la placa de SISPO sale de su centro de costos, no del texto del artículo
        mov.loc[es_s, "placa"] = mov.loc[es_s, "placa_sispo"]
        mov.loc[es_s, "placa_estado"] = mov.loc[es_s, "placa_estado_sispo"]
        por_int = mov.loc[es_s, "placa_estado"] == L.ESTADO_POR_INTERNO     # SISPO: la placa viene del centro de costos, no del texto
        sin_p = mov.loc[es_s, "placa"] == L.SIN_PLACA
        mov.loc[es_s, "placa_metodo"] = L.METODO_TEXTO
        mov.loc[es_s & por_int.reindex(mov.index, fill_value=False), "placa_metodo"] = L.METODO_INTERNO
        mov.loc[es_s & sin_p.reindex(mov.index, fill_value=False), "placa_metodo"] = L.METODO_PENDIENTE
        mov.loc[es_s, "numero_interno_texto"] = ""
        mov.loc[es_s, "placa_validacion"] = "Placa del centro de costos de SISPO"
    mov = L.aplicar_placas_manuales(mov, manual)
    mov = L.clasificar(mov, reglas, manual, catalogo)
    if es_s.any():                                      # el concepto sale SOLO de la base maestra (o queda pendiente); lo manual manda
        s = es_s & (mov["origen"] != "Manual")
        pend = s & (mov["concepto_sispo"] == L.PENDIENTE)
        mov.loc[s, "concepto"] = mov.loc[s, "concepto_sispo"]
        mov.loc[s, "concepto_sugerido"] = ""
        mov.loc[s, "regla"] = None
        for filtro, conf, tipo, origen in ((s & ~pend, "Alta", "Base maestra SISPO", "SISPO"), (pend, "", "", "Pendiente")):
            mov.loc[filtro, "confianza"] = conf
            mov.loc[filtro, "tipo_clasif"] = tipo
            mov.loc[filtro, "origen"] = origen
    mov = L.asignar_ambito(mov.assign(valor=pd.to_numeric(mov["valor"], errors="coerce").fillna(0.0)), pd.DataFrame(), tipos)
    fuera = set(excluidos["llave"]) if len(excluidos) else set()
    es_fuera = mov["llave"].isin(fuera)
    return mov, mov[~es_fuera].copy(), mov[es_fuera].copy()


def _empresas_por_placa(ppto: pd.DataFrame, mov: pd.DataFrame) -> dict:
    a = pd.concat([ppto[["placa", "empresa"]], mov[["placa", "empresa"]]], ignore_index=True)
    a = a[a["placa"].fillna("") != ""]
    return a.groupby("placa")["empresa"].agg(lambda s: "/".join(sorted(set(s)))).to_dict() if len(a) else {}


# ================================================================== piezas de pantalla
def _tono(est: str):
    return {"Sobre ejecutado": (E.ROJO, E.ROJO_SUAVE), "Sin presupuesto asignado": (E.ROJO, E.ROJO_SUAVE),
            "Presupuesto agotado": (E.AMBAR, E.AMBAR_SUAVE), "Pendiente de clasificación": (E.AMBAR, E.AMBAR_SUAVE),
            "Dentro del presupuesto": (E.VERDE, E.VERDE_SUAVE)}.get(est, (E.AZUL, E.AZUL_SUAVE))


def _sub_pres(S, base: str) -> str:
    """Texto bajo el presupuesto de los indicadores: con un mes elegido aclara que es el de ese mes."""
    return f"Presupuesto de {MESES_L[S.sel_mes - 1]} {S.cfg['anio']}" if S.sel_mes else base


def _factor_mes(d, cfg: dict, mes: int, asig=None, usuario: str | None = None) -> float | None:
    """Peso de `mes` en el presupuesto de la flota de UNA compañía (placas + generales). El presupuesto por placa y concepto se carga
    para todo el escenario, no por mes; el mensual real existe solo para el sub-rubro Flota (que incluye Tecnomecánica/SOAT, ya
    mensual). Por eso el peso es el del mes en el presupuesto mensual de Flota SIN Tecnomecánica/SOAT: así placas + generales + Tecno/SOAT
    del mes suman exactamente el presupuesto mensual de Flota. None si no hay presupuesto mensual de Flota que lo respalde."""
    kf = L.norm_texto(L.SUBRUBRO_FLOTA)
    pb = d.ppto_base[d.ppto_base["sub_rubro"].fillna("").astype(str).map(L.norm_texto) == kf]
    if usuario is not None and len(pb):
        pb = pb[asignacion.columna(pb, asig) == usuario]
    m0, m1 = cfg["meses"]
    rango = range(m0, m1 + 1)
    flota = pb.groupby("mes")["valor"].sum().reindex(rango, fill_value=0.0)
    ts = d.ts_mes[(d.ts_mes["anio"] == cfg["anio"]) & (d.ts_mes["mes"] >= m0) & (d.ts_mes["mes"] <= m1)].groupby("mes")["valor"].sum().reindex(rango, fill_value=0.0)
    neto = flota - ts
    if neto.sum() > 0 and neto[mes] >= 0:
        return float(neto[mes] / neto.sum())
    return float(flota[mes] / flota.sum()) if flota.sum() > 0 else None


def _ppto_del_mes(d, cfg: dict, mes: int, asig=None, usuario: str | None = None) -> tuple[pd.DataFrame, float | None]:
    """Presupuesto de UNA compañía para un solo mes, en el formato de `ppto_all`: placas y generales = presupuesto del escenario × peso del
    mes (`_factor_mes`); Tecnomecánica/SOAT = lo cargado para ese mes. Sin presupuesto mensual de Flota no se puede prorratear: se deja el
    del escenario y se devuelve factor None para que la pantalla lo avise."""
    f = _factor_mes(d, cfg, mes, asig, usuario)
    ppto = d.ppto.copy()
    if f is not None and len(ppto):
        ppto["valor"] = pd.to_numeric(ppto["valor"], errors="coerce").fillna(0.0)
        ppto["valor"] = ppto["valor"].where(~ppto["es_global"].isin([0, 1]), ppto["valor"] * f)
    ts = L.ts_periodo(d.ts_mes, dict(cfg, meses=(mes, mes))).assign(empresa=d.empresa)
    return pd.concat([ppto, ts], ignore_index=True), f


def _kpis(presupuesto: float, ejecutado: float, movimientos: int, hasta: str, sub_pres="Año completo"):
    t = L.con_metricas(pd.DataFrame({"presupuesto": [presupuesto], "ejecutado": [ejecutado],
                                     "movimientos": [movimientos]})).iloc[0]
    color, fondo = _tono(t["estado"])
    st.html(E.kpis([
        dict(label="Presupuesto asignado", valor=E.millones(presupuesto), sub=sub_pres, icono="wallet",
             color=E.AZUL, fondo=E.AZUL_SUAVE),
        dict(label=f"Ejecutado {hasta}", valor=E.millones(ejecutado),
             sub=f"{movimientos:,} movimientos".replace(",", "."), icono="receipt", color=E.AZUL, fondo=E.AZUL_SUAVE),
        dict(label="Saldo disponible", valor=E.millones(t["saldo"]), sub="Presupuesto − ejecutado",
             icono="piggy" if t["saldo"] >= 0 else "alert", color=E.AZUL if t["saldo"] >= 0 else E.ROJO,
             fondo=E.AZUL_SUAVE if t["saldo"] >= 0 else E.ROJO_SUAVE),
        dict(label="% de ejecución", valor=f'<span style="color:{color}">{E.pct_txt(t["pct"])}</span>',
             sub=t["estado"], icono="alert" if t["estado"] in ("Sobre ejecutado", "Sin presupuesto asignado") else "check",
             color=color, fondo=fondo),
    ]))


def _config() -> dict:
    return {
        "empresa": "Compañía",
        "placa": "Placa", "numero_interno": "N° interno", "tipo": "Tipo de vehículo", "concepto": "Concepto",
        "tipo_concepto": "Ámbito", "ambito": "Ámbito", "grupo": "Grupo", "sub_rubro": "Sub-rubro",
        "placas": st.column_config.NumberColumn("N° de placas", format="%d"),
        "texto_original": st.column_config.TextColumn("Descripción original (presupuesto)", width="large"),
        "presupuesto": st.column_config.NumberColumn("Presupuesto asignado", format="accounting"),
        "ejecutado": st.column_config.NumberColumn("Ejecutado", format="accounting"),
        "saldo": st.column_config.NumberColumn("Saldo disponible", format="accounting"),
        "pct": st.column_config.NumberColumn("% ejecución", format="percent"),
        "estado": "Estado", "movimientos": st.column_config.NumberColumn("Movimientos", format="%d"),
    }


def _tabla(df: pd.DataFrame, alto=380):
    st.dataframe(df, hide_index=True, width="stretch", height=alto, column_config=_config())


def _tabla_barras(df: pd.DataFrame, columna: str, col_nombre: str, alto=380):
    """Tabla con la barra de ejecución vs presupuesto; la tabla numérica (estado, movimientos) queda en un desplegable."""
    st.html(E.tabla_barras(df[~df[col_nombre].astype(str).str.startswith("Total")], columna, col_nombre))     # el total lo suma la tabla
    with st.expander("Ver como tabla", icon=":material/table:"):
        _tabla(df, alto)


def _tecnico() -> bool:
    """True solo cuando la vista se pinta desde Administración (`admin_revision_tecnica`): ahí viven las descargas, validaciones y
    herramientas técnicas. En la página del módulo no se muestran."""
    return bool(st.session_state.get("_mt_tecnico"))


def _tabla_movimientos(mov: pd.DataFrame, clave: str, archivo: str, vehiculo: bool = False):
    """Detalle de movimientos con búsqueda y descarga. Valores originales de SAP (signo SAP)."""
    cols = [c for c in ["empresa", "fecha", "mes", "tercero", "texto", "documento", "codigo_articulo", "cantidad", "cuenta_nombre",
                        "cc_nombre", "sub_rubro_sap", "valor", "llave"] if c in mov.columns]
    if vehiculo:
        cols = [c for c in ["ambito", "placa", "placa_detectada", "numero_interno_texto", "placa_metodo", "placa_validacion", "placa_estado"]
                if c in mov.columns] + cols
    buscar = st.text_input("Buscar", placeholder="Compañía, proveedor, texto, documento, placa, concepto…",
                           label_visibility="collapsed", key=f"mt_buscar_{clave}")
    vista = mov[cols].copy()
    if "fecha" in vista:
        vista["fecha"] = pd.to_datetime(vista["fecha"], errors="coerce")
    if buscar:
        m = vista.astype(str).apply(lambda c: c.str.contains(buscar, case=False, regex=False)).any(axis=1)
        vista = vista[m]
    vista = vista.sort_values("fecha", ascending=False)
    st.html(f'<p class="nf-card-s">{len(vista):,} movimientos · total '.replace(",", ".")
            + f'<b style="color:{E.TEXTO}">{E.pesos(vista["valor"].sum())}</b></p>')
    st.dataframe(vista, hide_index=True, width="stretch", height=420, column_config={
        "empresa": "Compañía",
        "fecha": st.column_config.DateColumn("Fecha", format="DD/MM/YYYY"),
        "ambito": "Ámbito", "placa": "Placa (final)", "placa_detectada": "Placa detectada en el texto",
        "placa_estado": "Identificación de placa",
        "numero_interno_texto": "N° interno identificado", "placa_metodo": "Método de identificación",
        "placa_validacion": "Validación placa / N° interno",
        "tercero": "Proveedor / tercero", "texto": st.column_config.TextColumn("Texto original", width="large"),
        "documento": "Documento", "cuenta_nombre": "Cuenta", "cc_nombre": "Centro de coste",
        "sub_rubro_sap": "Sub-rubro (SAP)", "valor": st.column_config.NumberColumn("Valor", format="accounting"),
        "codigo_articulo": "Referencia (SISPO)", "cantidad": st.column_config.NumberColumn("Cantidad", format="%g"),
        "llave": "ID del movimiento"})
    if _tecnico():
        st.download_button("Descargar movimientos", lambda d=vista: a_excel(d), f"{archivo}.xlsx",
                           icon=":material/download:", key=f"mt_dl_{clave}")


def _auditoria(S, m: pd.DataFrame, clave: str, archivo: str):
    """Tabla plana de los movimientos de la pestaña (con los mismos filtros que las cifras), para auditar y descargar."""
    if not S.es_admin:                                       # el detalle de movimientos es solo del administrador
        return
    with st.expander("Auditoría de movimientos · tabla completa", icon=":material/fact_check:", expanded=False):
        if m.empty:
            st.info("No hay movimientos con estos filtros.")
            return
        st.caption("Estos son los movimientos que componen la ejecución mostrada arriba (misma compañía y placa).")
        _tabla_movimientos(m, clave, archivo, vehiculo=True)


def _sin_ceros(t: pd.DataFrame) -> pd.DataFrame:
    """Quita los renglones con presupuesto = 0, ejecutado = 0 y sin movimientos. Un concepto con movimientos que netean 0
    (p. ej. un gasto y su reverso) se conserva: tiene detalle que explicar."""
    if t.empty:
        return t
    num = lambda c: pd.to_numeric(t[c], errors="coerce").fillna(0.0) if c in t else pd.Series(0.0, index=t.index)
    return t[(num("presupuesto").abs() > 0.5) | (num("ejecutado").abs() > 0.5) | (num("movimientos") > 0)]


def _filas_visual(t: pd.DataFrame, col: str = "concepto", por_empresa: dict | None = None, sub=None) -> list[dict]:
    """Filas de `E.tabla_visual` desde una tabla con presupuesto y ejecutado (mismas cifras, sin recalcular), de mayor a menor ejecución.
    `por_empresa` ({compañía: tabla con `col`, `presupuesto` y `ejecutado`}): cada fila se abre en sus compañías."""
    t = t.copy()
    for c in ("presupuesto", "ejecutado"):
        t[c] = pd.to_numeric(t[c], errors="coerce").fillna(0.0)
    t = t[(t["presupuesto"] != 0) | (t["ejecutado"] != 0)].sort_values(["ejecutado", "presupuesto"], ascending=False)
    filas = []
    for r in t.to_dict("records"):
        hijos = []
        for emp, d in (por_empresa or {}).items():
            if {"presupuesto", "ejecutado", col} <= set(d.columns):
                x = d[d[col] == r[col]]
                if len(x) and (x["presupuesto"].sum() or x["ejecutado"].sum()):
                    hijos.append(dict(nombre=emp, presupuesto=float(x["presupuesto"].sum()), ejecutado=float(x["ejecutado"].sum())))
        filas.append(dict(nombre=r[col], presupuesto=r["presupuesto"], ejecutado=r["ejecutado"], hijos=hijos if len(hijos) > 1 else [],
                          sub=sub(r) if sub else ""))
    return filas


def _participacion(pares: list[tuple], titulo: str):
    seg = E.segmentos_top(pares)
    if seg:
        st.markdown(f"**{titulo}**")
        st.html(E.barra_segmentada(seg))


def _grafico_ts_mensual(S, presupuesto_mes: pd.DataFrame, ejecucion: pd.DataFrame):
    meses = list(range(L.desde_mes(S.cfg), S.hasta_mes + 1)) if S.sel_mes else list(range(S.m0, S.m1 + 1))   # un mes: solo ese mes
    pm = presupuesto_mes.groupby("mes")["valor"].sum().reindex(meses, fill_value=0) / 1e6
    em = (ejecucion.groupby("mes")["valor"].sum().reindex(meses, fill_value=0) / 1e6).astype(float)
    em[em.index > S.hasta_mes] = None                       # no se dibuja lo que aún no ha pasado
    x = [f"{MESES[m - 1]} {str(S.cfg['anio'])[2:]}" for m in meses]
    if S.multi and "empresa" in ejecucion and ejecucion["empresa"].nunique() > 1:      # varias compañías: ejecución apilada por compañía
        por_e = {}
        for emp in [e for e in S.sel if e in set(ejecucion["empresa"])]:
            v = (ejecucion[ejecucion["empresa"] == emp].groupby("mes")["valor"].sum().reindex(meses, fill_value=0) / 1e6).astype(float)
            v[v.index > S.hasta_mes] = None
            por_e[emp] = v
        fig = figura_ppto_ejec_empresas(x, pm.to_numpy(), por_e)
        fig.update_layout(bargap=.25)
        st.plotly_chart(estilo_grafico(fig, 300), width="stretch", config={"displayModeBar": False})
        return
    fig = go.Figure()
    fig.add_bar(x=x, y=pm, name="Presupuesto", marker_color="#c9d4e4", marker_line_width=0, hovertemplate="%{y:,.1f} M")
    fig.add_bar(x=x, y=em, name="Ejecutado", marker_color=E.AZUL, marker_line_width=0, hovertemplate="%{y:,.1f} M")
    fig.update_layout(barmode="group", bargap=.25, yaxis=dict(tickformat=",.0f", ticksuffix=" M", rangemode="tozero"))
    st.plotly_chart(estilo_grafico(fig, 300), width="stretch", config={"displayModeBar": False})


# ================================================================== árbol desplegable hasta el movimiento
_CSS_ARBOL = """<style>
.mt-t{font-size:.84rem;width:100%;overflow-x:auto;background:#fff;border:1px solid #e3e9f2;border-radius:12px;color:#1b2a41}
.mt-f{display:grid;grid-template-columns:minmax(340px,4.2fr) 1.1fr 1.1fr 1.1fr .85fr 1.45fr;gap:.6rem;
 padding:.7rem 1rem;align-items:center;border-bottom:1px solid #eef1f6;min-width:980px}
.mt-h{font-weight:500;color:#6b7a90;font-size:.78rem;padding:.65rem 1rem;border-bottom:1px solid #e3e9f2}
.mt-n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.mt-t details>summary{list-style:none;cursor:pointer}
.mt-t details>summary::-webkit-details-marker{display:none}
.mt-t details>summary:hover{background:#f6f8fc}
.mt-nom{font-weight:600}
.mt-b1 .mt-nom,.mt-b2 .mt-nom,.mt-b3 .mt-nom{font-weight:500}
.mt-nom::before{content:"";display:inline-block;width:1.1rem}
details>summary .mt-nom::before{content:"›";color:#8a9bb5;font-size:1.15rem;line-height:1;font-weight:400;
 vertical-align:-.08rem;transition:transform .12s}
details[open]>summary .mt-nom::before{transform:rotate(90deg)}
.mt-b1{background:#fafbfd}.mt-b2{background:#f6f8fb}.mt-b3{background:#f2f5f9}
.mt-mov{font-size:.78rem;color:#33415c}.mt-mov .mt-nom,.mt-pp .mt-nom{font-weight:400}
.mt-pp{font-size:.78rem;color:#33415c;font-style:italic}
.mt-orig{display:block;font-size:.7rem;color:#8a9bb5;font-weight:400;margin-top:.1rem;word-break:break-word}
.mt-tag{font-size:.72rem;font-weight:400;color:#7a8aa3;margin-left:.6rem}
.mt-est{font-size:.76rem;font-weight:500;white-space:nowrap}
.mt-est i{display:inline-block;width:.45rem;height:.45rem;border-radius:50%;margin-right:.4rem;vertical-align:.05rem}
.mt-var{font-weight:600}
.mt-tot{font-weight:700;background:#f4f7fc;border-bottom:none}
.mt-filtro{display:inline-block;margin:.2rem 0 .6rem;padding:.35rem .8rem;border-radius:8px;background:#eaf1fb;
 color:#1f3a5f;font-size:.82rem}
</style>"""


def _n(x) -> str:
    return "" if pd.isna(x) else f"{x:,.0f}".replace(",", ".")


def _p(x) -> str:
    return "—" if pd.isna(x) else f"{x * 100:.1f}%".replace(".", ",")


def _m(x, exacto: bool = False) -> str:
    """Pesos como en el resumen general: millones con un decimal («$13,6 M»); por debajo del millón, o con exacto=True, pesos
    completos. El valor exacto siempre está en el atributo title (se ve al pasar el cursor)."""
    if x is None or pd.isna(x):
        return ""
    v = float(x)
    if exacto or abs(v) < 1e6:
        txt = f"${abs(v):,.0f}".replace(",", ".")
    else:
        txt = f"${abs(v) / 1e6:,.1f} M".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("−" if v <= -0.5 else "") + txt


def _cel(x, exacto: bool = False, color: str = "", clase: str = "") -> str:
    """Una celda numérica alineada a la derecha, con el valor exacto en el title."""
    if x is None or pd.isna(x):
        return '<span class="mt-n"></span>'
    estilo = f' style="color:{color}"' if color else ""
    return f'<span class="mt-n {clase}" title="{_n(x)}"{estilo}>{_m(x, exacto)}</span>'


def _celdas(r) -> str:
    """Presupuesto · Ejecutado · Variación (ejecutado − presupuesto: verde si queda por debajo, rojo si se pasa) · % ejecución · Estado."""
    color, _fondo = _tono(r["estado"])
    var = float(r["ejecutado"]) - float(r["presupuesto"])
    c_var = E.ROJO if var > 0.5 else (E.VERDE if var < -0.5 else "")
    pr, ej = float(r["presupuesto"]), float(r["ejecutado"])
    c_bar = E.color_barra(ej / pr if pr > 0 else float("nan"), ej, False)         # azul dentro, naranja >90 %, rojo si se pasa o no hay presupuesto
    return (_cel(r["presupuesto"]) + _cel(r["ejecutado"]) + _cel(var, color=c_var, clase="mt-var")
            + f'<span class="mt-n" style="color:{c_bar};font-weight:600">{_p(r["pct"])}</span>'
            + f'<span title="{escape(r["estado"])}">{E._bullet(pr, ej, c_bar)}</span>')


def _pl(n, singular: str, plural: str | None = None) -> str:
    """«1 placa» / «4 placas»."""
    n = int(n)
    return f"{n} {singular if n == 1 else (plural or singular + 's')}"


def _tags(*items) -> str:
    return "".join(f'<span class="mt-tag">{escape(str(t))}</span>' for t in items if t)


def _fila(nombre: str, celdas: str, nivel: int = 0, tags: str = "", orig: str = "", clase: str = "") -> str:
    """Un renglón del árbol. `nivel` indenta y da el tono de fondo (más hondo = más oscuro)."""
    sangria = f' style="padding-left:{1.5 * nivel:.1f}rem"' if nivel else ""
    extra = f'<span class="mt-orig">{escape(orig)}</span>' if orig else ""
    fondo = f" mt-b{min(nivel, 3)}" if nivel else ""
    return (f'<div class="mt-f{fondo} {clase}"><span class="mt-nom"{sangria}>{escape(nombre)}{tags}{extra}</span>{celdas}</div>')


def _bloque(cabeza: str, hijos: list[str], abierto: bool) -> str:
    if not hijos:
        return cabeza
    return f'<details{" open" if abierto else ""}><summary>{cabeza}</summary>{"".join(hijos)}</details>'


def _filas_mov(mv: pd.DataFrame, nivel: int, multi: bool, ver_placa: bool = False) -> list[str]:
    """Renglones de movimientos (fecha · documento · proveedor, y debajo el texto original). El valor va en la columna
    «Ejecutado», así la suma de los renglones es la ejecución del padre."""
    out = []
    if mv is None or mv.empty:
        return out
    for r in mv.sort_values("fecha").to_dict("records"):
        f = pd.to_datetime(r.get("fecha"), errors="coerce")
        cod = str(r.get("codigo_articulo") or "")
        if cod and cod != "nan":                        # línea de SISPO: referencia, artículo y cantidad; debajo, kardex y bodega
            cant = r.get("cantidad")
            partes = ["" if pd.isna(f) else f.strftime("%d/%m/%Y"), cod, str(r.get("articulo") or "")[:70]]
            extra = [f"cant. {cant:g}"] if cant is not None and not pd.isna(cant) else []
            debajo = " · ".join(x for x in (str(r.get("documento") or ""), str(r.get("tercero") or "")) if x)
        else:
            partes = ["" if pd.isna(f) else f.strftime("%d/%m/%Y"), str(r.get("documento") or ""), str(r.get("tercero") or "")]
            extra, debajo = [], str(r.get("texto") or "")
        partes = [x for x in partes if x and x != "nan"]
        placa = r.get("placa") if ver_placa else ""
        etiquetas = _tags(r.get("empresa") if multi else "", f"placa {placa}" if placa and placa != L.SIN_PLACA else "",
                          *extra, r.get("origen"))
        celdas = '<span></span>' + _cel(r.get("valor"), exacto=True) + '<span></span><span></span><span></span>'
        out.append(_fila(" · ".join(partes) or "(sin datos)", celdas, nivel, etiquetas, debajo, "mt-mov"))
    return out


def _filas_ppto_mes(S, placa: str, concepto: str, nivel: int) -> list[str]:
    """Renglones del presupuesto mensual de Tecnomecánica/SOAT: lo que compone el presupuesto del renglón padre."""
    out = []
    for mes, valor in S.ppto_mes.get((placa, concepto), []):
        if not valor:                                       # los meses en cero no aportan al presupuesto
            continue
        celdas = _cel(valor, exacto=True) + '<span></span><span></span><span></span><span></span>'
        out.append(_fila(f"Presupuesto {MESES[mes - 1]} {S.cfg['anio']}", celdas, nivel, clase="mt-pp"))
    return out


def _encabezado_arbol(primera: str) -> str:
    """Encabezado en una sola palabra (el primer nivel); la ruta completa queda en el title y en la nota bajo la tabla."""
    corto = primera.split(" / ")[0]
    return (f'<div class="mt-f mt-h"><span title="{escape(primera)}">{escape(corto)}</span><span class="mt-n">Presupuesto</span>'
            '<span class="mt-n">Ejecutado</span><span class="mt-n">Variación</span><span class="mt-n">% ejecución</span>'
            '<span>Ejecución vs presupuesto</span></div>')


def _fila_total(p: float, e: float, n: int) -> str:
    t = L.con_metricas(pd.DataFrame({"presupuesto": [p], "ejecutado": [e], "movimientos": [n]})).iloc[0]
    return f'<div class="mt-f mt-tot"><span class="mt-nom">Total</span>{_celdas(t)}</div>'


def _cierre(filas: list[str], p: float, e: float, n: int) -> str:
    return _CSS_ARBOL + '<div class="mt-t">' + "".join(filas) + _fila_total(p, e, n) + "</div>"


def _agrupar(mv: pd.DataFrame, claves: list[str]) -> dict:
    if mv.empty:
        return {}
    return {k if isinstance(k, tuple) else (k,): g for k, g in mv.groupby(claves, sort=False)}


def _totales(nodos: list[dict]):
    return (sum(n["presupuesto"] for n in nodos), sum(n["ejecutado"] for n in nodos), int(sum(n["movimientos"] for n in nodos)))


SIN_EJEC = "Otras placas sin ejecución"


def _sin_ejec(n) -> bool:
    """Placa con presupuesto pero sin un solo movimiento ni valor ejecutado (la «SIN PLACA IDENTIFICADA» nunca se agrupa)."""
    return n["placa"] != L.SIN_PLACA and abs(float(n["ejecutado"])) < 0.5 and int(n["movimientos"]) == 0


def _bloque_otras(S, otras: list, nivel: int, hijos: list[str]) -> str:
    """Una sola fila «Otras placas sin ejecución» con la suma de sus presupuestos; se abre en las placas."""
    t = L.con_metricas(pd.DataFrame({"presupuesto": [float(sum(n["presupuesto"] for n in otras))], "ejecutado": [0.0],
                                     "movimientos": [0]})).iloc[0]
    abierto = bool(getattr(S, "abrir_otras", False))
    return _bloque(_fila(SIN_EJEC, _celdas(t), nivel, _tags(_pl(len(otras), "placa"))), hijos, abierto)


def _bloques_placa(S, nodos, grupos: dict, embebe: bool, nivel0: int, abrir: set, con_tipo: bool = True, agrupar: bool = True) -> list[str]:
    """Bloques placa -> movimientos. `nivel0` es la sangría de la placa: 0 si es el primer nivel, 1 si cuelga de un tipo o de un grupo.
    Las placas sin ejecución se reúnen al final en «Otras placas sin ejecución» (con el total de su presupuesto)."""
    if agrupar:
        otras = [n for n in nodos if _sin_ejec(n)]
        activas = [n for n in nodos if not _sin_ejec(n)]
        if otras and activas:          # si TODAS las placas están sin ejecución no hace falta un nivel extra
            hijos_o = _bloques_placa(S, otras, grupos, embebe, nivel0 + 1, abrir, con_tipo, agrupar=False)
            return _bloques_placa(S, activas, grupos, embebe, nivel0, abrir, con_tipo, agrupar=False) + [_bloque_otras(S, otras, nivel0, hijos_o)]
    bloques = []
    for n in nodos:
        hijos = _filas_mov(grupos.get((n["placa"],)), nivel0 + 1, S.multi) if embebe else []
        interno = str(n.get("numero_interno") or "")
        etiqueta = _tags(str(n.get("tipo") or "")[:36] if con_tipo else "", f"N° interno {interno}" if interno and not con_tipo else "",
                         S.emp_placa.get(n["placa"]) if S.multi else "", _pl(int(n["movimientos"]), "movimiento") if n["movimientos"] else "")
        bloques.append(_bloque(_fila(n["placa"], _celdas(n), nivel0, etiqueta), hijos, nivel0 in abrir))
    return bloques


SIN_CONCEPTO = "Sin concepto presupuestal"
GENERALES = "Gastos generales (sin placa)"


def _categoria_placa(S, n: dict) -> str:
    """Concepto presupuestal de una placa: la descripción (columna TIPO VEHICULO) con que viene en el archivo de presupuesto.
    Una placa que no está en el presupuesto (o la «SIN PLACA IDENTIFICADA») queda en «Sin concepto presupuestal»."""
    if n["placa"] == L.SIN_PLACA:
        return SIN_CONCEPTO
    return S.tipo_ppto.get(n["placa"]) or SIN_CONCEPTO


def _categorias(S, nodos: list[dict], generales: pd.DataFrame | None) -> list[dict]:
    """Tipos de vehículo de Flota y Equipo de transporte (la descripción del archivo de presupuesto), en orden alfabético
    («Sin concepto presupuestal» al final), con sus placas (`nodos`). Los gastos generales (sin placa) van en UNA sola fila."""
    por: dict[str, list] = {}
    for n in nodos:
        por.setdefault(_categoria_placa(S, n), []).append(n)
    cats = [dict(nombre=k, nodos=v, general=False, placas=sum(1 for n in v if n["placa"] != L.SIN_PLACA),
                 presupuesto=float(sum(n["presupuesto"] for n in v)), ejecutado=float(sum(n["ejecutado"] for n in v)),
                 movimientos=int(sum(n["movimientos"] for n in v)), texto_original="") for k, v in por.items()]
    if generales is not None and len(generales):
        cats.append(dict(nombre=GENERALES, nodos=[], general=True, placas=0, presupuesto=float(generales["presupuesto"].sum()),
                         ejecutado=float(generales["ejecutado"].sum()), movimientos=int(generales["movimientos"].sum()), texto_original=""))
    return sorted(cats, key=lambda c: (c["nombre"] == SIN_CONCEPTO, c["nombre"]))


def _df_categorias(cats: list[dict], total: bool = True) -> pd.DataFrame:
    t = pd.DataFrame([dict(categoria=c["nombre"], placas=c["placas"], presupuesto=c["presupuesto"], ejecutado=c["ejecutado"],
                           movimientos=c["movimientos"]) for c in cats],
                     columns=["categoria", "placas", "presupuesto", "ejecutado", "movimientos"])
    if t.empty:
        return t.astype({"placas": int, "presupuesto": float, "ejecutado": float, "movimientos": int}).assign(
            saldo=pd.Series(dtype=float), pct=pd.Series(dtype=float), estado=pd.Series(dtype=str))
    if total:
        t.loc[len(t)] = dict(categoria="Total", placas=int(t["placas"].sum()), presupuesto=t["presupuesto"].sum(),
                             ejecutado=t["ejecutado"].sum(), movimientos=int(t["movimientos"].sum()))
    return L.con_metricas(t)


def _resumen_grupos(nodos: list[dict], clave, total: bool = False) -> pd.DataFrame:
    """Una fila por grupo de placas (tipo de vehículo, con/sin presupuesto…): placas, presupuesto, ejecutado, saldo, % y estado.
    Es la MISMA suma de los nodos del árbol, así la tabla resumen y el árbol siempre coinciden."""
    filas: dict = {}
    for n in nodos:
        g = filas.setdefault(clave(n), dict(placas=0, presupuesto=0.0, ejecutado=0.0, movimientos=0))
        g["placas"] += 0 if n["placa"] == L.SIN_PLACA else 1
        g["presupuesto"] += float(n["presupuesto"])
        g["ejecutado"] += float(n["ejecutado"])
        g["movimientos"] += int(n["movimientos"])
    t = pd.DataFrame([dict(grupo=k, **v) for k, v in filas.items()], columns=["grupo", "placas", "presupuesto", "ejecutado", "movimientos"])
    if t.empty:
        return t.astype({"placas": int, "presupuesto": float, "ejecutado": float, "movimientos": int}).assign(
            saldo=pd.Series(dtype=float), pct=pd.Series(dtype=float), estado=pd.Series(dtype=str))
    if total:
        t.loc[len(t)] = dict(grupo="Total", placas=int(t["placas"].sum()), presupuesto=t["presupuesto"].sum(),
                             ejecutado=t["ejecutado"].sum(), movimientos=int(t["movimientos"].sum()))
    return L.con_metricas(t)


def _html_grupos_ts(S, bloques: list[tuple], mov_amb: pd.DataFrame, abrir: set, titulo: str, concepto: str) -> str:
    """Árbol de UN concepto (Tecnomecánica o SOAT): grupo («Placas con presupuesto» / «Otras placas») -> placa -> presupuesto
    mensual y movimientos. `bloques` = [(nombre del grupo, nodos)]; los grupos vacíos no se dibujan."""
    grupos = _agrupar(mov_amb, ["placa", "concepto"])
    embebe = len(mov_amb) <= MAX_MOV_ARBOL
    filas, todos = [_encabezado_arbol(titulo)], []
    for nombre, nodos in bloques:
        if not nodos:
            continue
        todos += nodos
        tp, te, tm = _totales(nodos)
        t = L.con_metricas(pd.DataFrame({"presupuesto": [tp], "ejecutado": [te], "movimientos": [tm]})).iloc[0]
        hijos = []
        for n in nodos:
            nietos = _filas_ppto_mes(S, n["placa"], concepto, 2)
            if embebe:
                nietos += _filas_mov(grupos.get((n["placa"], concepto)), 2, S.multi)
            etiqueta = _tags(str(n.get("tipo") or "")[:36], S.emp_placa.get(n["placa"]) if S.multi else "")
            hijos.append(_bloque(_fila(n["placa"], _celdas(n), 1, etiqueta), nietos, 1 in abrir))
        filas.append(_bloque(_fila(nombre, _celdas(t), 0, _tags(_pl(len(nodos), "placa"))), hijos, 0 in abrir))
    tp, te, tm = _totales(todos)
    return _cierre(filas, tp, te, tm)


# ================================================================== reasignar y eliminar movimientos


# ================================================================== pestañas
def _movs(S, ambito: str) -> pd.DataFrame:
    m = S.vistas["movimientos"]
    return m[m["ambito"] == ambito]


def _toggle_abrir(S, key: str, etiqueta: str = "Desplegar movimientos", hondo: int = 2) -> set:
    """Niveles que se abren de entrada: con una placa seleccionada, hasta los movimientos (`hondo` = niveles que se abren);
    si no, solo el primer nivel."""
    abrir = st.toggle(etiqueta, value=bool(S.placa), key=key)
    return (set(range(hondo)) if S.placa else {0}) if abrir else set()


def _aviso_arbol(m: pd.DataFrame):
    if len(m) > MAX_MOV_ARBOL:
        st.info(f"Hay {len(m):,} movimientos en esta vista: para que la página siga ágil, el detalle de cada placa no se incrusta "
                "en el árbol. Filtra por placa o ábrelo completo en «Auditoría de movimientos».".replace(",", "."),
                icon=":material/info:")


def _flota_datos(S, est_f=None):
    """Placas de Flota y gastos generales (sin placa) con el filtro de estado aplicado. Los generales no se atribuyen a una placa:
    se ocultan cuando hay una placa seleccionada."""
    v = S.vistas
    nodos = L.arbol_placas(v, None, None, est_f or None)
    g = v["globales"]
    if S.placa:
        g = g.iloc[0:0]
    elif est_f:
        g = g[g["estado"].isin(est_f)]
    return nodos, g, _categorias(S, nodos, g)


def _tabla_referencias_excel(mv: pd.DataFrame) -> pd.DataFrame:
    """Las 5 referencias de mayor participación (las de la pantalla, de `L.referencias_top`) + «Otras referencias y movimientos sin
    referencia» + TOTAL = el total de mantenimiento sobre el que se calcula cada %."""
    top, total, _ = L.referencias_top(mv)
    filas = [{"Referencia": r.referencia, "Artículo": r.articulo, "Valor ejecutado": float(r.ejecutado), "% del total": float(r.participacion),
              "Movimientos": int(r.movimientos), "Placas": int(r.placas), "Cantidad": float(r.cantidad)} for r in top.itertuples()]
    resto = total - float(top["ejecutado"].sum())
    filas.append({"Referencia": "", "Artículo": "Otras referencias y movimientos sin referencia", "Valor ejecutado": resto,
                  "% del total": resto / total if total else 0.0, "Movimientos": len(mv) - int(top["movimientos"].sum()), "Placas": None, "Cantidad": None})
    filas.append({"Referencia": "TOTAL", "Artículo": "", "Valor ejecutado": total, "% del total": 1.0 if total else 0.0,
                  "Movimientos": len(mv), "Placas": None, "Cantidad": None})
    return pd.DataFrame(filas)


def _excel_informe_meses(S, nodos: list[dict], mp: pd.DataFrame, mg: pd.DataFrame, g_gen: pd.DataFrame, mv: pd.DataFrame) -> bytes:
    """Informe «ejecución vs presupuesto» de Flota con la ejecución SEPARADA POR MES (ejecución septiembre, ejecución octubre…; sin el
    acumulado): por placa, los gastos generales sin placa y las 5 referencias de mayor participación. Son las mismas cifras de la pantalla
    (mismo filtro de estado y de placa); las columnas de meses suman el «Ejecutado» que se ve."""
    cfg, hasta_mes = S.cfg, S.hasta_mes
    hojas = {}
    filas = [{k: v for k, v in n.items() if k not in ("hijos", "nivel")} for n in nodos]
    pp = _sin_ceros(pd.DataFrame(filas)) if filas else pd.DataFrame()
    if len(pp):
        hojas["Por placa"] = L.tabla_por_mes(pp.drop(columns=["saldo", "concepto"], errors="ignore"), mp[mp["placa"].isin(set(pp["placa"]))],
                                             ["placa"], cfg, hasta_mes)
    if len(g_gen):
        gg = L.con_metricas(pd.DataFrame({"ambito": [L.AMB_GEN], "presupuesto": [float(g_gen["presupuesto"].sum())],
                                          "ejecutado": [float(g_gen["ejecutado"].sum())], "movimientos": [int(g_gen["movimientos"].sum())]}))
        hojas["Gastos generales sin placa"] = L.tabla_por_mes(gg.drop(columns=["saldo"], errors="ignore"), mg, ["ambito"], cfg, hasta_mes, total=None)
    hojas["Referencias principales"] = _tabla_referencias_excel(mv)
    titulo = (f"Ejecución vs presupuesto por mes · Flota y Equipo de transporte · {S.escenario} · {S.hasta}"
              + (f" · placa {S.placa}" if S.placa else "") + " · Variación = ejecución − presupuesto")
    return L.escribir_informe_mensual(hojas, titulo)


def _vista_mes(S, mes: int):
    """Vista de Flota de UN mes: presupuesto del mes (el de cada placa se prorratea con
    el peso del mes en el presupuesto mensual de Flota; Tecnomecánica/SOAT ya son mensuales) y solo los movimientos de ese mes. `mes` = 0:
    la vista de la página tal cual (todo el periodo seleccionado). Devuelve (S con esas vistas, movimientos de placas)."""
    if not mes:
        return S, _movs(S, L.AMB_PLACAS)
    usuario_ = None if S.ver_todo else S.ctx.usuario
    ppto_u = pd.concat([_ppto_del_mes(S.datos_e[e], S.cfg, mes, S.asig, usuario_)[0] for e in S.sel], ignore_index=True)
    m = S.mov_todos[S.mov_todos["empresa"].isin(S.sel)]
    m = m[pd.to_numeric(m["mes"], errors="coerce") == mes]
    v2 = L.calcular(ppto_u, m, S.oficial, S.placa, S.tipos)
    S2 = SimpleNamespace(**{**vars(S), "vistas": v2})
    S2.cfg, S2.hasta_mes, S2.hasta = dict(S.cfg, meses=(mes, S.cfg["meses"][1])), mes, f"{MESES_L[mes - 1]} {S.cfg['anio']}"
    return S2, _movs(S2, L.AMB_PLACAS)


def _top_desviacion(nodos: list[dict], n: int = 10) -> list[dict]:
    """Las `n` placas con mayor diferencia (en valor absoluto) entre ejecutado y presupuesto, de mayor a menor. Se excluye «SIN PLACA
    IDENTIFICADA» (no es un vehículo) y las placas sin presupuesto ni ejecución."""
    c = [x for x in nodos if x["placa"] != L.SIN_PLACA and (float(x["presupuesto"]) != 0 or float(x["ejecutado"]) != 0)]
    return sorted(c, key=lambda x: (-abs(float(x["ejecutado"]) - float(x["presupuesto"])), x["placa"]))[:n]


def _top_sobre(nodos: list[dict], n: int = 10) -> list[dict]:
    """Las `n` placas que más se pasaron de su presupuesto (ejecutado − presupuesto > 0), de mayor a menor exceso. Una placa sin
    presupuesto y con ejecución cuenta como sobre ejecutada por todo lo ejecutado. No entra «SIN PLACA IDENTIFICADA» (no es un vehículo)."""
    c = [x for x in nodos if x["placa"] != L.SIN_PLACA and float(x["ejecutado"]) - float(x["presupuesto"]) > 0.5]
    return sorted(c, key=lambda x: (-(float(x["ejecutado"]) - float(x["presupuesto"])), x["placa"]))[:n]


def _html_tipos(S, cats: list[dict], mp: pd.DataFrame, abrir: set) -> str:
    """Árbol tipo de vehículo -> placa -> movimiento. Los gastos generales (sin placa) van en una sola fila, así el total es el de los indicadores."""
    grupos = _agrupar(mp, ["placa"])
    embebe = len(mp) <= MAX_MOV_ARBOL
    met = _df_categorias(cats, total=False).to_dict("records")
    filas = [_encabezado_arbol("Tipo de vehículo / placa / movimiento")]
    vistos = []
    for c, t in sorted(zip(cats, met), key=lambda q: -q[0]["ejecutado"]):
        if c["presupuesto"] == 0 and c["ejecutado"] == 0:
            continue
        vistos.append(c)
        nodos = [n for n in sorted(c["nodos"], key=lambda n: (-float(n["ejecutado"]), -float(n["presupuesto"])))
                 if n["presupuesto"] != 0 or n["ejecutado"] != 0]
        hijos = _bloques_placa(S, nodos, grupos, embebe, 1, abrir, con_tipo=False) if nodos else []
        sub = _pl(c["placas"], "placa") if c["placas"] else ("general" if c["general"] else "")
        filas.append(_bloque(_fila(c["nombre"], _celdas(t), 0, _tags(sub)), hijos, 0 in abrir))
    return _cierre(filas, sum(c["presupuesto"] for c in vistos), sum(c["ejecutado"] for c in vistos), int(sum(c["movimientos"] for c in vistos)))


def _movs_vista(S, nodos: list[dict], g_gen: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Movimientos que componen los indicadores de la pestaña con el filtro de estado aplicado: los de las placas que se ven y, si se ven,
    los de los gastos generales. Es la base de las 5 referencias: su suma es el «Ejecutado» del indicador."""
    mp, mg = _movs(S, L.AMB_PLACAS), _movs(S, L.AMB_GEN)
    return mp[mp["placa"].isin({n["placa"] for n in nodos})], (mg if len(g_gen) else mg.iloc[0:0])


def _limpiar_sel(key: str, opciones):
    """Si la opción elegida en un selectbox ya no está (los filtros cambiaron la lista), se descarta para que tome la primera."""
    if key in st.session_state and st.session_state[key] not in set(opciones):
        del st.session_state[key]


def _detalle_referencia(S, mv: pd.DataFrame, r) -> None:
    """Todo lo de UNA referencia dentro de la vista: sus cifras, en qué placas y meses se gastó y sus movimientos."""
    d = L.movimientos_referencia(mv, r.referencia)
    d = d.assign(valor=pd.to_numeric(d["valor"], errors="coerce").fillna(0.0), mes=pd.to_numeric(d["mes"], errors="coerce"))
    color = E.AZUL
    st.html(E.kpis([
        dict(label="Valor ejecutado", valor=E.millones(float(r.ejecutado)), sub=E.pesos(float(r.ejecutado)), icono="receipt", color=color, fondo=E.AZUL_SUAVE),
        dict(label="% del mantenimiento total", valor=E.pct_txt(float(r.participacion)), sub="Sobre el ejecutado de los indicadores",
             icono="check", color=color, fondo=E.AZUL_SUAVE),
        dict(label="Movimientos", valor=f"{int(r.movimientos):,}".replace(",", "."), sub=_pl(int(r.placas), "placa") if r.placas else "sin placa asignada",
             icono="receipt", color=color, fondo=E.AZUL_SUAVE),
        dict(label="Cantidad", valor=f"{float(r.cantidad):,.0f}".replace(",", "."), sub="Unidades según SISPO", icono="wallet", color=color, fondo=E.AZUL_SUAVE),
    ]))
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Por placa**")
        pl = d.groupby("placa")["valor"].sum().sort_values(ascending=False)
        pl = pl[pl.abs() > 0.5]
        if len(pl):
            st.html(E.lista_participacion([(k, float(v)) for k, v in pl.head(10).items()], total=float(r.ejecutado), formato=E.pesos))
            if len(pl) > 10:
                st.caption(f"Se muestran las 10 placas de mayor valor de {len(pl)}.")
        else:
            st.caption("Sin valor por placa.")
    with c2:
        st.markdown("**Por mes**")
        mes = d.groupby("mes")["valor"].sum()
        mes = mes[mes.abs() > 0.5]
        if len(mes):
            st.html(E.lista_participacion([(f"{MESES_L[int(k) - 1].capitalize()} {S.cfg['anio']}", float(v)) for k, v in mes.items()],
                                          total=float(r.ejecutado), formato=E.pesos))
        else:
            st.caption("Sin valor por mes.")
    with st.expander(f"Movimientos de la referencia ({len(d)})", icon=":material/list:"):
        cols = [c for c in ["fecha", "placa", "documento", "tercero", "cantidad", "valor"] if c in d.columns]
        t = d.sort_values("fecha", ascending=False)[cols].assign(fecha=lambda x: pd.to_datetime(x["fecha"], errors="coerce"))
        st.dataframe(t, hide_index=True, width="stretch", height=min(380, 60 + 35 * len(t)), column_config={
            "fecha": st.column_config.DateColumn("Fecha", format="DD/MM/YYYY"), "placa": "Placa", "documento": "Documento",
            "tercero": "Bodega / tercero", "cantidad": st.column_config.NumberColumn("Cantidad", format="%g"),
            "valor": st.column_config.NumberColumn("Valor", format="accounting")})


def _card_referencias(S, mv: pd.DataFrame):
    """Las 5 referencias de mayor participación en el valor total de mantenimiento de la vista (misma base que los indicadores), con un
    selector para consultar cada una. Se recalcula con el estado, la placa, el escenario y el corte."""
    top, total, sin_ref = L.referencias_top(mv)
    with st.container(key="mt_card_refs"):
        titulo_tarjeta(f"Las {L.N_REFERENCIAS} referencias de mayor participación en el mantenimiento",
                       f"{S.escenario} · ejecutado {S.hasta}" + (f" · placa {S.placa}" if S.placa else "")
                       + ". % = valor de la referencia ÷ ejecutado total de mantenimiento de esta vista.")
        if top.empty:
            st.caption("No hay movimientos con referencia (SISPO) en esta vista.")
            return
        opciones = list(top["referencia"])
        _limpiar_sel("mt_ref_sel", opciones)
        por_ref = {r.referencia: r for r in top.itertuples()}
        st.html(E.lista_participacion([(f"{r.referencia} · {r.articulo}", float(r.ejecutado)) for r in top.itertuples()], total=total, formato=E.pesos))
        sel = st.selectbox("Consultar una referencia", opciones, key="mt_ref_sel",
                           format_func=lambda c: f"{c} · {por_ref[c].articulo} — {E.pesos(float(por_ref[c].ejecutado))} ({E.pct_txt(float(por_ref[c].participacion))})")
        _detalle_referencia(S, mv, por_ref[sel])
        cubre = float(top["ejecutado"].sum())
        st.caption(f"Las {len(top)} referencias suman {E.pesos(cubre)} ({E.pct_txt(cubre / total if total else 0)}) de {E.pesos(total)}. "
                   f"{E.pesos(sin_ref)} ({E.pct_txt(sin_ref / total if total else 0)}) son movimientos sin referencia (SAP sin detalle de SISPO): "
                   "cuentan en el total, pero no en ninguna referencia.")


def _tab_flota(S):
    """Flota y Equipo de transporte: indicadores, las 5 referencias de mayor participación (con su detalle), las 10 placas con mayor sobre
    ejecución y la ejecución por tipo de vehículo, con los datos que el perfil puede ver. Solo el administrador tiene además la carga
    mensual de SISPO, la auditoría de movimientos y las descargas técnicas."""
    if S.es_admin and _tecnico():
        _sispo_panel(S)                                 # estado del SISPO aplicado: es técnico, vive en Administración
    v = S.vistas
    with st.container(key="mt_card_filtros_placas"):
        f1, _ = st.columns([1.4, 1.6], vertical_alignment="bottom")
        est_f = f1.multiselect("Estado de ejecución", ESTADOS, placeholder="Todos los estados", key="mt_f_estado")
    nodos, g_gen, cats = _flota_datos(S, est_f)
    g_gen = _sin_ceros(g_gen)                           # los gastos generales en 0 (presupuesto y ejecución) tampoco se muestran
    # «Otras placas sin ejecución» se abre sola cuando la persona busca justamente esas placas (una placa o el estado «Sin ejecución»)
    S.abrir_otras = bool(S.placa) or bool(est_f and set(est_f) <= {"Sin ejecución"})
    t_cats = _df_categorias(cats)
    tot = t_cats.iloc[-1] if len(t_cats) else dict(presupuesto=0.0, ejecutado=0.0, movimientos=0)
    _kpis(float(tot["presupuesto"]), float(tot["ejecutado"]), int(tot["movimientos"]), S.hasta,
          _sub_pres(S, f"{S.escenario}") + (f" · placa {S.placa}" if S.placa else ""))
    if S.placa:
        st.info(f"Con la placa **{S.placa}** seleccionada no se muestran los gastos generales: son gastos de la operación y no "
                "se atribuyen a ninguna placa.", icon=":material/info:")
    mp, mg = _movs_vista(S, nodos, g_gen)
    mv = pd.concat([mp, mg], ignore_index=True)
    _card_referencias(S, mv)
    if len(g_gen):                                      # los gastos generales no tienen placa: un solo total, para que nada quede fuera de los indicadores
        st.caption(f"Los indicadores incluyen {E.pesos(float(g_gen['ejecutado'].sum()))} ejecutados en gastos generales sin placa "
                   f"(presupuesto {E.pesos(float(g_gen['presupuesto'].sum()))}): gastos de la operación que no se atribuyen a ninguna placa.")
    if _tecnico():
        nombre_inf = "ejecucion_vs_presupuesto_por_mes_" + str(S.hasta).replace(" ", "_").replace("–", "-") + (f"_{S.placa}" if S.placa else "") + ".xlsx"
        st.download_button("Descargar informe de placas (ejecución vs presupuesto por mes)", lambda: _excel_informe_meses(S, nodos, mp, mg, g_gen, mv),
                           nombre_inf, icon=":material/download:", key="mt_dl_informe_meses", disabled=not nodos and g_gen.empty,
                           help="Por placa y gastos generales, con presupuesto, ejecución de CADA mes por separado (p. ej. septiembre y octubre), variación "
                                "y % de ejecución, más las 5 referencias de mayor participación. No trae el acumulado. Respeta los filtros de estado y placa.")
    if S.es_admin and not (est_f or S.placa):
        r = v["resumen"]
        esperado = r.loc[r["ambito"].isin([L.AMB_PLACAS, L.AMB_GEN]), ["presupuesto", "ejecutado"]].sum()
        dp, de = tot["presupuesto"] - esperado["presupuesto"], tot["ejecutado"] - esperado["ejecutado"]
        if abs(dp) >= 1 or abs(de) >= 1:
            st.error(f"Los indicadores no coinciden con Placas + Generales: presupuesto {E.pesos(dp)}, ejecutado {E.pesos(de)}.")
    opc_mes = [0, *range(L.desde_mes(S.cfg), S.hasta_mes + 1)]
    with st.container(key="mt_card_tipo_veh"):
        titulo_tarjeta("Las 10 placas con mayor sobre ejecución",
                       "Sobre ejecución = ejecutado − presupuesto (solo placas que se pasaron), de mayor a menor. Cada placa se abre en sus movimientos.")
        mes_sel = st.selectbox("Mes", opc_mes, index=len(opc_mes) - 1 if len(opc_mes) > 1 else 0, key="mt_mes_informe_recl",
                               format_func=lambda x: f"Periodo seleccionado ({S.hasta})" if x == 0 else f"{MESES_L[x - 1].capitalize()} {S.cfg['anio']}",
                               help="Un mes: la ejecución de ese mes contra su presupuesto (el de cada placa se prorratea con el peso del mes en el "
                                    "presupuesto mensual de Flota). Este Top 10 y la tabla por tipo de vehículo usan el mismo mes y las mismas cifras.")
        S_m, mp_m = _vista_mes(S, mes_sel)
        nodos_m, g_m, cats_m = _flota_datos(S_m, est_f)
        g_m = _sin_ceros(g_m)
        cats_m = _categorias(S_m, nodos_m, g_m)
        top = _top_sobre(nodos_m)
        if top:
            mov_top = mp_m[mp_m["placa"].isin({x["placa"] for x in top})]
            abrir = _toggle_abrir(S, "mt_abrir_top_sobre", "Desplegar movimientos", hondo=1)
            filas = [_encabezado_arbol("Placa / movimiento")] + _bloques_placa(
                S_m, top, _agrupar(mov_top, ["placa"]), len(mov_top) <= MAX_MOV_ARBOL, 0, abrir, agrupar=False)
            tp, te, tm = _totales(top)
            st.html(_cierre(filas, tp, te, tm))
            tot_sobre = sum(float(x["ejecutado"]) - float(x["presupuesto"]) for x in nodos_m
                            if x["placa"] != L.SIN_PLACA and float(x["ejecutado"]) - float(x["presupuesto"]) > 0.5)
            st.caption(f"{_pl(len(top), 'placa')} de {sum(1 for x in nodos_m if x['placa'] != L.SIN_PLACA and float(x['ejecutado']) - float(x['presupuesto']) > 0.5)} "
                       f"sobre ejecutadas: el total es el de estas placas, no el de toda la flota. Su sobre ejecución suma "
                       f"{E.pesos(sum(float(x['ejecutado']) - float(x['presupuesto']) for x in top))} de {E.pesos(tot_sobre)} en toda la flota. "
                       + ("Sin presupuesto cargado para el mes: la sobre ejecución es igual a lo ejecutado. " if not any(float(x["presupuesto"]) for x in top) else ""))
        else:
            st.caption("Ninguna placa supera su presupuesto en este periodo (o aún no hay presupuesto ni ejecución por placa).")
    with st.container(key="mt_card_tipos"):
        titulo_tarjeta("Ejecución por tipo de vehículo",
                       f"{S_m.escenario} · ejecutado {S_m.hasta}. Cada tipo se abre en sus placas y cada placa, en sus movimientos. "
                       "Usa el mes elegido arriba.")
        if any(c["presupuesto"] != 0 or c["ejecutado"] != 0 for c in cats_m):
            abrir_t = _toggle_abrir(S, "mt_abrir_tipos", "Desplegar placas", hondo=2)
            st.html(_html_tipos(S_m, cats_m, mp_m, abrir_t))
            _participacion([(c["nombre"], c["ejecutado"]) for c in cats_m if c["ejecutado"] > 0], "Participación de cada tipo de vehículo en lo ejecutado")
        else:
            st.caption("Aún no hay presupuesto ni ejecución por tipo de vehículo.")
    _auditoria(S, mv if not S.placa else mp, "flota", "mantenimiento_flota")


GRUPO_CON, GRUPO_SIN = "Placas con presupuesto", "Otras placas"


def _tab_ts(S):
    """Tecnomecánica y SOAT: dos conceptos independientes, cada uno con sus propios indicadores, grupos y detalle por placa."""
    if S.ts_scen.empty:
        st.warning("Aún no hay presupuesto de Tecnomecánica y SOAT cargado. El administrador lo carga en Administración, pestaña «Mantenimiento y Operaciones». "
                   "Mientras tanto se muestra solo la ejecución.", icon=":material/warning:")
    d = S.vistas["ts_placa_concepto"]
    t = pd.DataFrame({"concepto": L.CONCEPTOS_TS}).merge(
        d.groupby("concepto", as_index=False).agg(presupuesto=("presupuesto", "sum"), ejecutado=("ejecutado", "sum"),
                                                   movimientos=("movimientos", "sum")), how="left")
    t[["presupuesto", "ejecutado", "movimientos"]] = t[["presupuesto", "ejecutado", "movimientos"]].fillna(0)
    t["movimientos"] = t["movimientos"].astype(int)
    t = L.con_metricas(t)[["concepto", "presupuesto", "ejecutado", "saldo", "pct", "estado", "movimientos"]]
    with st.container(key="mt_card_ts_res"):
        titulo_tarjeta("Tecnomecánica y SOAT por separado",
                       f"{S.escenario} · ejecutado {S.hasta}" + (f" · placa {S.placa}" if S.placa else " · todas las placas"))
        _tabla_barras(t, "Concepto", "concepto", 120)
    t_tec, t_soat = st.tabs(["Tecnomecánica", "SOAT"])
    with t_tec:
        _ts_concepto(S, L.CONCEPTO_TECNO, "tec")
    with t_soat:
        _ts_concepto(S, L.CONCEPTO_SOAT, "soat")


def _ts_concepto(S, concepto: str, k: str):
    """Una sola categoría (Tecnomecánica o SOAT): indicadores, vehículos con y sin presupuesto, detalle por placa y mes a mes."""
    v = S.vistas
    est_f = st.multiselect("Estado de ejecución", ESTADOS, placeholder="Todos los estados", key=f"mt_f_estado_ts_{k}")
    todos = L.arbol_ts(v, None, [concepto], est_f or None)
    # solo placas con algo que mostrar (presupuesto, ejecución o movimientos); una placa «tiene presupuesto» si su presupuesto > 0
    nodos = [n for n in todos if n["presupuesto"] != 0 or n["ejecutado"] != 0 or n["movimientos"] > 0]
    con = [n for n in nodos if n["presupuesto"] > 0]
    sin = [n for n in nodos if n["presupuesto"] <= 0]
    tp, te, tm = _totales(nodos)
    _kpis(tp, te, tm, S.hasta, _sub_pres(S, f"{S.escenario}") + (f" · placa {S.placa}" if S.placa else ""))

    if not S.es_admin:                  # el administrador ve estos mismos grupos, ya desplegables en placas, en «Detalle por vehículo»
        resumen = _resumen_grupos(nodos, lambda n: GRUPO_CON if n["presupuesto"] > 0 else GRUPO_SIN, total=True)
        orden = {GRUPO_CON: 0, GRUPO_SIN: 1, "Total": 2}
        resumen = resumen.sort_values("grupo", key=lambda c: c.map(orden)).reset_index(drop=True)
        with st.container(key=f"mt_card_ts_grupos_{k}"):
            titulo_tarjeta(f"{concepto.capitalize() if concepto != L.CONCEPTO_SOAT else 'SOAT'}: vehículos con y sin presupuesto asignado",
                           f"{S.escenario} · ejecutado {S.hasta} · «{GRUPO_SIN}» = placas sin presupuesto de este concepto (con o sin ejecución)")
            _tabla_barras(resumen[["grupo", "placas", "presupuesto", "ejecutado", "saldo", "pct", "estado", "movimientos"]], "Grupo", "grupo", 40 + 35 * len(resumen))
    e = _movs(S, L.AMB_TS)
    e = e[e["concepto"] == concepto]
    if S.es_admin:
        with st.container(key=f"mt_card_ts_placa_{k}"):
            titulo_tarjeta("Detalle por vehículo", f"{GRUPO_CON} / {GRUPO_SIN} → placa → presupuesto mensual y movimientos")
            abrir = _toggle_abrir(S, f"mt_abrir_ts_{k}", hondo=2)
            _aviso_arbol(e)
            st.html(_html_grupos_ts(S, [(GRUPO_CON, con), (GRUPO_SIN, sin)], e, abrir, "Grupo / placa / detalle", concepto))
            st.caption("De entrada solo se ven los dos grupos; cada uno se abre en sus placas y cada placa en su presupuesto mes a mes "
                       "(en cursiva) y en los movimientos que componen su ejecución. «SIN PLACA IDENTIFICADA» (dentro de "
                       f"«{GRUPO_SIN}»): movimientos cuyo texto no trae una placa del listado oficial.")
    pm = S.ts_scen[S.ts_scen["concepto"] == concepto]
    if S.placa:
        pm = pm[pm["placa"] == S.placa]
    with st.container(key=f"mt_card_ts_mes_{k}"):
        titulo_tarjeta("Mes a mes", "Presupuesto vs ejecutado (millones de pesos)")
        _grafico_ts_mensual(S, pm, e)
    _auditoria(S, e, f"ts_{k}", f"mantenimiento_{k}")


# ================================================================== reclasificación mensual con SISPO (administrador)
def _pesos2(c) -> str:
    """Centavos (o pesos con decimales) en formato colombiano: 1.053.124.780,14"""
    v = float(c)
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _sispo_cargar_maestro(ctx, m: pd.DataFrame, reemplazar: bool, archivo: str):
    """Guarda la base maestra de referencias. Por defecto ACTUALIZA (agrega las nuevas y corrige el concepto de las existentes,
    sin tocar las demás); «reemplazar» deja solo lo que trae el archivo."""
    exigir_admin(ctx)
    ahora_txt = ahora().strftime("%Y-%m-%d %H:%M")
    if reemplazar:
        ctx.con.execute("DELETE FROM mtto_sispo_ref")
    else:
        for i in range(0, len(m), 200):
            parte = list(m["codigo"].iloc[i:i + 200])
            ctx.con.execute("DELETE FROM mtto_sispo_ref WHERE codigo IN (" + ",".join("?" * len(parte)) + ")", tuple(parte))
    insertar_por_lotes(ctx, "mtto_sispo_ref(codigo, articulo, concepto, usuario, fecha, categoria, bodega)",
                        [(r.codigo, r.articulo, r.concepto, ctx.usuario, ahora_txt, r.categoria, r.bodega) for r in m.itertuples()])
    ctx.con.commit()
    ctx.registrar_carga(ctx.usuario, "Base maestra SISPO", archivo, f"{len(m)} referencias" + (" (reemplazo total)" if reemplazar else ""))


def _cond_cuenta(col: str, cuenta: str) -> tuple[str, tuple]:
    """Condición SQL «es de esta cuenta». Lo guardado antes de existir las cuentas no la trae (NULL o vacío): es de la flota."""
    if cuenta == L.SISPO_CUENTA:
        return f"({col}=? OR {col} IS NULL OR {col}='')", (cuenta,)
    return f"{col}=?", (cuenta,)


def _sispo_guardar_lineas(ctx, empresa: str, periodo: int, cuenta: str, lin: pd.DataFrame):
    """Reescribe las líneas de UNA cuenta de un periodo (borra las anteriores y las inserta): aplicar dos veces el mismo archivo
    deja lo mismo, y reprocesar una cuenta no toca las demás."""
    cond, par = _cond_cuenta("cuenta_nombre", cuenta)
    ctx.con.execute(f"DELETE FROM mtto_sispo_lineas WHERE empresa=? AND periodo=? AND {cond}", (empresa, int(periodo), *par))
    insertar_por_lotes(ctx, "mtto_sispo_lineas(empresa, periodo, id_kardex, bodega, fecha_mov, codigo, articulo, cantidad, "
                             "costo_unidad, costo_sin_iva, costo_con_iva, centro_costo, cc_codigo, cc_nombre, cuenta_nombre, placa, "
                             "placa_estado, concepto, concepto_estado, valor_sap)",
                        [(empresa, int(periodo), r.id_kardex, r.bodega, a_db(r.fecha_mov), r.codigo, r.articulo, a_db(r.cantidad),
                          a_db(r.costo_unidad), a_db(r.costo_sin_iva), a_db(r.costo_con_iva), r.centro_costo, r.cc_codigo,
                          r.cc_nombre, cuenta, r.placa, r.placa_estado, r.concepto, r.concepto_estado, a_db(r.valor_sap))
                         for r in lin.itertuples()], lote=40)


def _sispo_aplicar(ctx, empresa: str, periodo: int, cuenta: str, lin: pd.DataFrame, sap: pd.DataFrame, conc: dict, archivo: str,
                   huella: str, huella_m: str, generico: str):
    """Aplica (o reprocesa) la reclasificación de UNA cuenta de UN periodo. Idempotente: reemplaza lo aplicado antes para esa
    compañía, periodo y cuenta, sin tocar las otras cuentas. Solo se ejecuta si la conciliación cuadra (tolerancia de redondeo de $1) y si todo lo
    que se va a guardar es de esa cuenta; las validaciones se repiten aquí, no solo en la pantalla."""
    exigir_admin(ctx)
    if not conc["cuadra"]:
        raise ValueError(f"{cuenta}: el total de SISPO no coincide con el de SAP; no se aplica la reclasificación.")
    if len(lin) and lin["id_kardex"].astype(str).str.startswith(L.PREFIJO_ID_SINTETICO).any():
        raise ValueError(f"{cuenta}: el SISPO no trae «IdKardex» (los identificadores «{L.PREFIJO_ID_SINTETICO}n» son provisionales); no se aplica.")
    if len(lin) and not (lin["cuenta"] == cuenta).all():
        raise ValueError(f"{cuenta}: hay salidas de otra cuenta en la lista a aplicar; no se aplica.")
    if len(sap) and (L.cuenta_sap(sap) != cuenta).any():
        raise ValueError(f"{cuenta}: hay movimientos de SAP de otra cuenta en lo que se va a reemplazar; no se aplica.")
    ahora_txt = ahora().strftime("%Y-%m-%d %H:%M")
    for t in ("mtto_sispo_reemplazados", "mtto_sispo_periodo"):
        cond, par = _cond_cuenta("cuenta", cuenta)
        ctx.con.execute(f"DELETE FROM {t} WHERE empresa=? AND periodo=? AND {cond}", (empresa, int(periodo), *par))
    guardar = lin.assign(fecha_mov=lin["fecha"].dt.strftime("%Y-%m-%d %H:%M:%S"), cuenta_nombre=cuenta, valor_sap=L.valor_sap_ajustado(lin, sap))
    _sispo_guardar_lineas(ctx, empresa, periodo, cuenta, guardar)
    vacia = pd.Series("", index=sap.index)
    col = lambda c: (sap[c] if c in sap else vacia).fillna("")
    insertar_por_lotes(ctx, "mtto_sispo_reemplazados(empresa, periodo, llave, fecha_mov, documento, cc, texto, valor, gerencia, codigo, "
                             "cuenta, sub_rubro, sub_rubro_sap)",
                        [(empresa, int(periodo), str(l), str(f)[:10], str(d), str(c), str(t), float(v), str(g), str(k), cuenta, str(sr), str(ss))
                         for l, f, d, c, t, v, g, k, sr, ss in zip(col("llave"), col("fecha"), col("documento"), col("cc"), col("texto"),
                                                                   col("valor"), col("gerencia"), col("codigo"), col("sub_rubro"),
                                                                   col("sub_rubro_sap"))])
    n_pend = int((lin["concepto"] == L.PENDIENTE).sum())
    ctx.con.execute("INSERT INTO mtto_sispo_periodo(empresa, periodo, archivo, huella, huella_maestro, usuario, fecha, n_lineas, "
                    "n_pendientes, valor_sispo, valor_sap, diferencia, estado, n_reemplazados, generico, cuenta) "
                    "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (empresa, int(periodo), archivo, huella, huella_m, ctx.usuario, ahora_txt, len(lin), n_pend,
                     conc["sispo_c"] / 100, conc["sap_c"] / 100, conc["diferencia_c"] / 100,
                     "Conciliado", len(sap), generico, cuenta))
    ctx.con.commit()
    ctx.registrar_carga(ctx.usuario, "Reclasificación SISPO", archivo,
                        f"{empresa} {periodo} · {cuenta}: {len(lin)} líneas · {len(sap)} movimientos de SAP reemplazados")


def _sispo_revertir(ctx, empresa: str, periodo: int, cuenta: str):
    """Quita la reclasificación de UNA cuenta de un periodo: vuelven sus movimientos genéricos de SAP tal como estaban."""
    exigir_admin(ctx)
    for t, col in (("mtto_sispo_lineas", "cuenta_nombre"), ("mtto_sispo_reemplazados", "cuenta"), ("mtto_sispo_periodo", "cuenta")):
        cond, par = _cond_cuenta(col, cuenta)
        ctx.con.execute(f"DELETE FROM {t} WHERE empresa=? AND periodo=? AND {cond}", (empresa, int(periodo), *par))
    ctx.con.commit()
    ctx.registrar_carga(ctx.usuario, "Reversión reclasificación SISPO", "pantalla", f"{empresa} {periodo} · {cuenta}")


def _sispo_reasignar(ctx, empresa: str, periodo: int, cuenta: str, maestro: pd.DataFrame, catalogos: dict) -> tuple[int, int]:
    """Vuelve a cruzar las líneas YA aplicadas de una cuenta y periodo con la base maestra vigente (sin necesitar el SISPO otra
    vez). Los valores no cambian, solo el concepto; devuelve (líneas que cambiaron de concepto, pendientes que quedan)."""
    exigir_admin(ctx)
    cond, par = _cond_cuenta("cuenta_nombre", cuenta)
    lin = ctx.leer(f"SELECT * FROM mtto_sispo_lineas WHERE empresa=? AND periodo=? AND {cond}", (empresa, int(periodo), *par))
    if lin.empty:
        return 0, 0
    nuevo = L.sispo_cruzar_cuentas(lin.assign(cuenta=cuenta), maestro, catalogos)
    cambios = int((nuevo["concepto"] != lin["concepto"]).sum())
    _sispo_guardar_lineas(ctx, empresa, periodo, cuenta, nuevo)
    n_pend = int((nuevo["concepto"] == L.PENDIENTE).sum())
    cond, par = _cond_cuenta("cuenta", cuenta)
    ctx.con.execute(f"UPDATE mtto_sispo_periodo SET huella_maestro=?, n_pendientes=? WHERE empresa=? AND periodo=? AND {cond}",
                    (L.sispo_huella_maestro(maestro), n_pend, empresa, int(periodo), *par))
    ctx.con.commit()
    ctx.registrar_carga(ctx.usuario, "Reasignación conceptos SISPO", "pantalla", f"{empresa} {periodo} · {cuenta}: {cambios} líneas con concepto nuevo")
    return cambios, n_pend


def _excel_historico_sispo(ctx) -> bytes:
    """Histórico acumulado del SISPO aplicado: TODAS las compañías, periodos y cuentas que hay en la base (mtto_sispo_lineas /
    mtto_sispo_periodo). Se arma al momento de descargar, así siempre trae lo último y crece con cada periodo que se aplica. Hojas:
    «Histórico SISPO» (una fila por salida), «Resumen» (compañía × periodo × cuenta × concepto) y «Periodos aplicados»."""
    lin = ctx.leer("SELECT * FROM mtto_sispo_lineas ORDER BY periodo, empresa, fecha_mov, id_kardex")
    per = ctx.leer("SELECT empresa, periodo, cuenta, archivo, usuario, fecha, n_lineas, n_pendientes, valor_sispo, valor_sap, diferencia, estado, "
                   "n_reemplazados FROM mtto_sispo_periodo ORDER BY periodo, empresa, cuenta")
    if len(lin):
        lin["cuenta_nombre"] = lin["cuenta_nombre"].map(lambda x: L.cuenta_de(x) or L.SISPO_CUENTA)
        lin["fecha_mov"] = pd.to_datetime(lin["fecha_mov"], errors="coerce")
    if len(per):
        per["cuenta"] = per["cuenta"].map(lambda x: L.cuenta_de(x) or L.SISPO_CUENTA)
    nombres = {"empresa": "Compañía", "periodo": "Periodo", "cuenta_nombre": "Cuenta", "id_kardex": "IdKardex", "bodega": "Bodega",
               "fecha_mov": "Fecha", "codigo": "Referencia", "articulo": "Artículo", "cantidad": "Cantidad", "costo_unidad": "Costo unidad",
               "costo_sin_iva": "Costo sin IVA", "costo_con_iva": "Costo con IVA (SISPO)", "centro_costo": "Centro de costo (SISPO)",
               "cc_codigo": "Código centro de costo", "cc_nombre": "Nombre centro de costo", "placa": "Placa", "placa_estado": "Estado de la placa",
               "concepto": "Concepto", "concepto_estado": "Estado del concepto", "valor_sap": "Valor (signo SAP)"}
    hist = lin[[c for c in nombres if c in lin.columns]].rename(columns=nombres) if len(lin) else pd.DataFrame(columns=list(nombres.values()))
    if len(lin):
        res = (lin.groupby(["empresa", "periodo", "cuenta_nombre", "concepto"], dropna=False)
               .agg(salidas=("id_kardex", "size"), referencias=("codigo", "nunique"), placas=("placa", "nunique"), valor=("valor_sap", "sum"))
               .reset_index().rename(columns={"empresa": "Compañía", "periodo": "Periodo", "cuenta_nombre": "Cuenta", "concepto": "Concepto",
                                              "salidas": "Salidas", "referencias": "Referencias", "placas": "Placas", "valor": "Valor (signo SAP)"}))
    else:
        res = pd.DataFrame(columns=["Compañía", "Periodo", "Cuenta", "Concepto", "Salidas", "Referencias", "Placas", "Valor (signo SAP)"])
    per = per.rename(columns={"empresa": "Compañía", "periodo": "Periodo", "cuenta": "Cuenta", "archivo": "Archivo", "usuario": "Usuario",
                              "fecha": "Aplicado", "n_lineas": "Salidas", "n_pendientes": "Pendientes", "valor_sispo": "Valor SISPO",
                              "valor_sap": "Valor SAP", "diferencia": "Diferencia", "estado": "Estado", "n_reemplazados": "Mov. SAP reemplazados"})
    return excel_hojas({"Histórico SISPO": hist, "Resumen": res, "Periodos aplicados": per})


def _catalogos_cuentas(S) -> dict:
    """Conceptos del presupuesto de cada cuenta. Hoy solo la flota tiene catálogo propio (sus conceptos por placa); las demás
    cuentas no lo tienen, y L.sispo_cruzar_cuentas las trata como tales (concepto del maestro, sin cruzar de cuenta)."""
    return {L.SISPO_CUENTA: S.catalogo}


def _sispo_analizar(S, up, maestro: pd.DataFrame):
    """Lee el SISPO y arma todo el análisis de las siete cuentas (memoria por archivo: no se vuelve a leer en cada interacción)."""
    llave = (getattr(up, "name", ""), len(up.getvalue()), L.sispo_huella_maestro(maestro), tuple(S.catalogo).__hash__(),
             tuple(sorted(S.registro_placas.itertuples(index=False, name=None))).__hash__(), "cuentas7")
    memo = st.session_state.get("_mt_sispo_memo")
    if memo and memo[0] == llave:
        return memo[1]
    d = L.sispo_leer(up)
    lin, info = L.sispo_filtrar(d, L.SISPO_CUENTAS)
    res = dict(info=info, periodos=L.sispo_periodos(lin), empresa_probable=L.sispo_empresa_probable(lin) if len(lin) else None, original=d)
    lin = L.sispo_placas(lin, S.registro_placas)
    lin = L.sispo_cruzar_cuentas(lin, maestro, _catalogos_cuentas(S))
    res.update(lin=lin, n_referencias=int(d.loc[d["codigo"] != "", "codigo"].nunique()))
    st.session_state["_mt_sispo_memo"] = (llave, res)
    return res


def admin_base_maestra(ctx):
    """Carga de la base maestra de referencias y conceptos (se usa desde Administración)."""
    exigir_admin(ctx)
    maestro = ctx.leer("SELECT codigo, articulo, concepto, fecha, categoria FROM mtto_sispo_ref")
    if maestro.empty:
        st.warning("Aún no hay base maestra cargada: adjunta el Excel con «Bodega», «Articulo», «Texto», «Clasificación» y «ELEMENTO».",
                   icon=":material/warning:")
    else:
        st.info(f"Base vigente: {len(maestro):,} referencias · {maestro['concepto'].nunique()} elementos · última actualización "
                f"{maestro['fecha'].max()}.".replace(",", "."), icon=":material/database:")
        if "categoria" in maestro and maestro["categoria"].fillna("").ne("").any():
            res = (maestro.assign(categoria=maestro["categoria"].replace("", "(sin clasificación)"))
                   .groupby("categoria").agg(Elementos=("concepto", "nunique"), Referencias=("codigo", "count")).reset_index()
                   .rename(columns={"categoria": "Clasificación"}).sort_values("Referencias", ascending=False))
            with st.expander("Referencias por clasificación"):
                st.dataframe(res, hide_index=True, width="stretch")
    up_m = st.file_uploader("Base maestra (.xlsx): adjúntala la primera vez o cuando quieras actualizarla", type=["xlsx"],
                            key="mt_sispo_up_maestro")
    if up_m:
        try:
            nuevo, im = L.sispo_maestro_leer(up_m)
        except Exception as e:
            st.error(f"No pude leer la base maestra: {e}")
            nuevo, im = None, None
        if nuevo is not None:
            if im["conflictos"]:
                st.error(f"{len(im['conflictos'])} referencias tienen dos conceptos distintos en el archivo (no se adivina cuál): "
                         + ", ".join(im["conflictos"][:10]), icon=":material/error:")
            if im["sin_dato"]:
                st.warning(f"{im['sin_dato']} filas sin código o sin concepto no se cargan.")
            c_m1, c_m2 = st.columns([1, 2], vertical_alignment="center")
            reemplazar = c_m2.checkbox("Reemplazar toda la base (borra las referencias que no estén en este archivo)", key="mt_sispo_reemplazar")
            if c_m1.button(f"Cargar {len(nuevo)} referencias", key="mt_sispo_cargar_maestro", disabled=bool(im["conflictos"]),
                           icon=":material/upload:"):
                _sispo_cargar_maestro(ctx, nuevo, reemplazar, getattr(up_m, "name", "base maestra"))
                st.success("Base maestra actualizada. Los periodos ya aplicados conservan sus conceptos hasta que los reasignes en Mantenimiento.")
                st.rerun()


def _sispo_elegir(ctx):
    """El SISPO guardado en Administración que se va a procesar (el más reciente por defecto), o None si no hay."""
    import sispo_fuente
    g = sispo_fuente.listar(ctx.leer)
    if g.empty:
        return None
    nombres = {(r.empresa, int(r.periodo)): f"{r.empresa} · {MESES_L[int(r.periodo) % 100 - 1].capitalize()} {int(r.periodo) // 100} · {r.archivo}"
               for r in g.itertuples()}
    clave = st.selectbox("SISPO guardado", list(nombres), format_func=nombres.get, key="mt_sispo_guardado")
    return sispo_fuente.abrir(ctx.leer, *clave)


def _sispo_panel(S):
    """Pantalla del proceso mensual: base maestra, SISPO del mes, validación, conciliación y aplicación. Solo administrador."""
    exigir_admin(S.ctx)
    ctx = S.ctx
    with st.expander("Cargar SISPO del mes y reemplazar las salidas de inventario (administrador)", icon=":material/inventory_2:", expanded=True):
        resultado = st.session_state.pop("_mt_sispo_msg", None)          # resultado de la última aplicación (el rerun borraría un st.success directo)
        if resultado:
            (st.success if resultado[0] == "ok" else st.error)(resultado[1], icon=":material/check_circle:" if resultado[0] == "ok" else ":material/error:")
        st.caption("Reemplaza el movimiento genérico «Salida de inventario <mes>» de SAP por el detalle de SISPO: una línea por referencia "
                   "y placa, con el concepto de la base maestra. Se hace CUENTA POR CUENTA (" + "; ".join(L.SISPO_CUENTAS) + "): cada "
                   "salida de SISPO solo se asigna a la cuenta de su propio número («CUENTA») y reemplaza únicamente los genéricos de SAP "
                   "de esa misma clase de coste. Cada mes se usa el SISPO de ESE mes, cargado en Administración. Una cuenta solo "
                   "se aplica si su valor total de SISPO coincide con lo que SAP tiene como genérico (tolerancia de redondeo: hasta $1) (se compara solo por valor, "
                   "no por centro de coste); las que no cuadran quedan sin tocar y se informan.")
        maestro = ctx.leer("SELECT codigo, articulo, concepto, fecha FROM mtto_sispo_ref")
        st.markdown("**1. Base maestra de referencias y conceptos**")
        if maestro.empty:
            st.warning("Aún no hay base maestra cargada: se carga en Administración, pestaña «Mantenimiento y Operaciones».",
                       icon=":material/warning:")
        else:
            st.info(f"Base vigente: {len(maestro):,} referencias · {maestro['concepto'].nunique()} conceptos · última actualización "
                    f"{maestro['fecha'].max()}.".replace(",", "."), icon=":material/database:")
        st.markdown("**2. SISPO del mes**")
        up = _sispo_elegir(ctx)
        if up is None:
            st.info("No hay SISPO guardado. Se carga en Administración, pestaña «Mantenimiento y Operaciones».", icon=":material/upload_file:")
        elif maestro.empty:
            st.error("Primero carga la base maestra (Administración, pestaña «Mantenimiento y Operaciones»).")
        else:
            try:
                a = _sispo_analizar(S, up, maestro[["codigo", "articulo", "concepto"]])
            except Exception as e:
                st.error(f"No pude leer el SISPO: {e}")
                a = None
            if a is not None:
                _sispo_resultado(S, a, getattr(up, "name", "SISPO"), maestro, up)
        _sispo_periodos(S, maestro)


def _sispo_operaciones(S, up, empresa: str, periodo) -> dict | None:
    """El MISMO archivo que se aplica en Mantenimiento alimenta también el SISPO de Operaciones (rubro 3.1): se carga una sola vez.
    Muestra lo que Operaciones tomaría y devuelve el análisis y su estado («nuevo», «igual» o «distinto»), o None si no se puede
    (el módulo Operaciones no está disponible, no hay periodo único o el archivo no se pudo leer). Las lecturas se guardan en memoria
    por archivo para no releer el Excel en cada interacción."""
    if up is None or not periodo:
        return None
    import importlib
    PO, falla = None, None
    for nombre in ("operaciones", "ppto_oper"):                 # import perezoso: Mantenimiento sigue funcionando sin Operaciones
        try:
            PO = importlib.import_module(nombre)
            break
        except ModuleNotFoundError as e:
            if e.name != nombre:                                # el módulo existe pero le falta una dependencia: se informa esa falla
                falla = e
                break
        except Exception as e:
            falla = e
            break
    if PO is None:
        st.warning("No pude cargar el módulo Operaciones" + (f" ({falla})" if falla else " (busqué «operaciones.py» y «ppto_oper.py» junto a este módulo)")
                   + ": el SISPO se aplicará solo en Mantenimiento.", icon=":material/warning:")
        return None
    try:
        PO._asegurar_tablas(S.ctx)
        llave = ("ops", getattr(up, "name", ""), len(up.getvalue()), _huella_codigo(PO),      # la huella evita reusar un análisis hecho con reglas anteriores
                 tuple(S.ctx.leer("SELECT codigo, item FROM oper_item_map").itertuples(index=False, name=None)).__hash__(),
                 tuple(S.ctx.leer("SELECT item FROM oper_ppto")["item"]).__hash__())
        memo = st.session_state.get("_mt_sispo_ops_memo")
        if memo and memo[0] == llave:
            a_ops = memo[1]
        else:
            a_ops = PO.sispo_analizar(S.ctx, up)
            st.session_state["_mt_sispo_ops_memo"] = (llave, a_ops)
        estado = PO.sispo_estado(S.ctx, empresa, periodo, a_ops)
    except Exception as e:
        st.error(f"No pude preparar el SISPO de Operaciones: {e}. Mantenimiento se puede aplicar igual; Operaciones queda sin este periodo.",
                 icon=":material/error:")
        return None
    with st.expander("Lo que tomará Operaciones (rubro 3.1) de este mismo archivo", icon=":material/sync_alt:", expanded=False):
        st.dataframe(a_ops["resumen"].rename(columns={"hoja": "Hoja", "lineas": "Salidas", "referencias": "Referencias", "cantidad": "Cantidad",
                                                      "valor": "Valor"}), hide_index=True, width="stretch", column_config={
            "Salidas": st.column_config.NumberColumn(format="%d"), "Referencias": st.column_config.NumberColumn(format="%d"),
            "Cantidad": st.column_config.NumberColumn(format="localized"), "Valor": st.column_config.NumberColumn(format="accounting")})
        st.dataframe(pd.DataFrame(a_ops["embudo"], columns=["Filtro de Operaciones (acumulado)", "Filas que quedan"]), hide_index=True, width="stretch",
                     column_config={"Filas que quedan": st.column_config.NumberColumn(format="%d")})
        st.caption("Operaciones usa toda la cuenta OTROS (cualquier centro de costo, salvo «Staf Mantenimiento») y la Papelería de sus centros autorizados (ALDC: 5; ALSM: 4), grupos 5 y 7 (o ítems del presupuesto), cuentas ÚTILES, PAPELERÍA Y OTROS u "
                   "OTROS, sin Staf Mantenimiento. Papelería va en cantidades. El reparto solo se aplica en Operaciones cuando la cuenta OTROS cuadra al "
                   "centavo con SAP (se ve en la tabla de validación de arriba).")
        if a_ops["huerfanos"]:
            st.warning("Valores de «Concepto» que no coinciden con ningún ítem del presupuesto de Operaciones (esas líneas se clasifican por la tabla "
                       "de equivalencias o por grupo): " + ", ".join(a_ops["huerfanos"]), icon=":material/rule:")
    texto = {"nuevo": "Operaciones: este periodo todavía no está guardado; se guardará al aplicar.",
             "igual": "Operaciones: ya tiene este periodo con el mismo archivo; no hay nada que cambiar allí.",
             "distinto": "Operaciones: ya tiene este periodo, pero distinto; se reemplazará (no se duplica)."}[estado]
    st.info(texto, icon=":material/sync_alt:")
    for b in a_ops["bloqueos"]:
        st.error(f"Operaciones no se guardará: {b}", icon=":material/block:")
    return dict(PO=PO, a=a_ops, estado=estado, bloqueos=a_ops["bloqueos"])


def _huella_codigo(PO) -> str:
    """Huella del código que clasifica el SISPO de Operaciones: si cambian las reglas, el análisis guardado en la sesión deja de valer."""
    import hashlib
    try:
        return hashlib.md5(open(PO.OS.__file__, "rb").read()).hexdigest()
    except Exception:
        return ""


def _sispo_evaluar(S, a: dict, empresa: str, periodo, maestro: pd.DataFrame) -> dict:
    """Todo lo que hay que saber ANTES de aplicar un SISPO, sin dibujar nada: bloqueos del archivo, conciliación por cuenta (con la
    revisión por sub-rubro y la validación contra el archivo original), pendientes y qué cuentas se aplican o ya están aplicadas. Lo usan
    la pantalla de Mantenimiento y la aplicación automática al guardar el SISPO en Administración: así las dos aplican lo mismo."""
    ctx, lin, info = S.ctx, a["lin"], a["info"]
    bloqueos, periodos = [], a["periodos"]
    inferida = a["empresa_probable"]
    if inferida and inferida != empresa:
        bloqueos.append(f"El archivo parece de {inferida}, pero elegiste {empresa}.")
    if len(periodos) != 1:
        bloqueos.append("El SISPO debe traer un solo periodo de cierre; trae: " + (", ".join(map(str, periodos)) or "ninguno") + ".")
    elif periodos[0] // 100 != int(S.cfg["anio"]):
        bloqueos.append(f"El periodo es de {periodos[0] // 100}, pero el escenario elegido arriba es de {S.cfg['anio']}: cámbialo para procesarlo.")
    por = L.sispo_conciliar_cuentas(lin, S.sap_salidas, empresa, periodo)
    for v in por.values():                      # si el genérico está en varios sub-rubros, cada uno debe quedar igual que en SAP
        if v["estado"] == "Cuadra":
            t = L.sispo_cuadre_destinos(v["lin"], v["sap"])
            if not t["cuadra"].all():
                v["estado"], v["destinos"] = "No cuadra por sub-rubro", t
    bloqueos += L.sispo_validar_cuentas(lin, a["original"], por)
    faltan_col = L.sispo_sin_columnas_clave(a["original"])
    if faltan_col["sin_id"] or faltan_col["sin_codigo"]:         # el lector las tolera (para poder diagnosticar), pero aplicar exige ambas
        nombres = " ni ".join(n for n, f in (("«IdKardex»", faltan_col["sin_id"]), ("«Codigo Articulo»", faltan_col["sin_codigo"])) if f)
        bloqueos.append(f"El archivo no trae {nombres}: son obligatorias para aplicar (el IdKardex identifica cada salida y la referencia "
                        "es lo que se cruza con la base maestra). Descarga el SISPO completo e inténtalo de nuevo.")
    if info["con_mas_de_2_decimales"]:
        bloqueos.append(f"{info['con_mas_de_2_decimales']} valores del SISPO traen más de 2 decimales: no se redondean, revisa el archivo.")
    if info["repetidos"]:
        bloqueos.append(f"{info['repetidos']} IdKardex aparecen repetidos: revisa el archivo para no duplicar movimientos.")
    huella_m = L.sispo_huella_maestro(maestro[["codigo", "concepto"]])
    previo = ctx.leer("SELECT cuenta, huella, huella_maestro, fecha, usuario, estado FROM mtto_sispo_periodo WHERE empresa=? AND periodo=?",
                      (empresa, int(periodo or 0)))
    previo = {(L.cuenta_de(r.cuenta) or L.SISPO_CUENTA): r for r in previo.itertuples()}
    por_aplicar, plan = [], []
    for cta, v in por.items():
        if v["estado"] != "Cuadra":
            continue
        h, p0 = L.sispo_huella(v["lin"]), previo.get(cta)
        if p0 is not None and p0.huella == h and p0.huella_maestro == huella_m and p0.estado != ESTADO_APLICACION_SIN_SAP_HEREDADA:
            plan.append((cta, "Ya aplicada con este mismo archivo y base maestra: no hay nada que cambiar", f"{p0.fecha} · {p0.usuario}"))
        else:
            por_aplicar.append((cta, h))
            accion = "Aplicar" if p0 is None else (
                "Reprocesar: la aplicación anterior fue sin conciliar con SAP; se reemplaza (no se duplica)"
                if p0.estado == ESTADO_APLICACION_SIN_SAP_HEREDADA else "Reprocesar: reemplaza lo aplicado antes (no se duplica)")
            plan.append((cta, accion, "" if p0 is None else f"{p0.fecha} · {p0.usuario}"))
    return dict(por=por, bloqueos=bloqueos, n_pend_cta={c: int((v["lin"]["concepto"] == L.PENDIENTE).sum()) for c, v in por.items()},
                reg=info["por_cuenta"].set_index("cuenta")["registros"], huella_m=huella_m, por_aplicar=por_aplicar, plan=plan)


def _sispo_ejecutar(ctx, ev: dict, empresa: str, periodo: int, archivo: str, ops: dict | None, con_mtto: bool = True) -> tuple[list, str | None]:
    """Aplica lo evaluado: las cuentas que cuadran en Mantenimiento (si `con_mtto`) y, si hay algo que cambiar, Operaciones con el mismo archivo.
    Devuelve (lo que se aplicó, falla de Operaciones o None). Es idempotente: reaplicar el mismo archivo no duplica."""
    hechas = []
    if con_mtto:
        for cta, h in ev["por_aplicar"]:
            v = ev["por"][cta]
            gen = " / ".join(sorted({str(t) for t in v["sap"]["texto"]}))
            _sispo_aplicar(ctx, empresa, periodo, cta, v["lin"], v["sap"], v["conc"], archivo, h, ev["huella_m"], gen)
            hechas.append(cta)
    falla_ops = None
    if ops and ops["estado"] != "igual" and not ops["bloqueos"]:
        try:
            n_ops = ops["PO"].sispo_guardar(ctx, empresa, periodo, ops["a"], archivo)
            leido = ctx.leer("SELECT n_lineas FROM oper_sispo_periodo WHERE empresa=? AND periodo=?", (empresa, int(periodo)))
            if leido.empty:                                  # comprobación de lectura: que de verdad quedó en la base
                falla_ops = "se ejecutó el guardado pero el periodo no aparece en la tabla de Operaciones."
            else:
                hechas.append(f"Operaciones ({n_ops} líneas, verificado en la base)")
        except Exception as e:
            falla_ops = str(e)
    return hechas, falla_ops


def datos_placas(ctx, empresa: str, anio: int, mes: int, version=None):
    """Para la presentación: la flota de UN mes por placa y por referencia, con los mismos cálculos de la pantalla de Flota (mismo
    SISPO aplicado y presupuesto del mes prorrateado). Devuelve (vistas, escenario) o (None, motivo)."""
    esc = P.escenario_para(anio, mes, version)
    if esc is None:
        return None, f"no hay un escenario presupuestal de Flota que cubra {MESES_L[int(mes) - 1]} de {anio}" + (f" con el {P.etiqueta(version)}" if version else "")
    leer = ctx.leer
    _asegurar_tablas(ctx)
    cfg = dict(L.ESCENARIOS[esc], escenario=esc, desde=int(mes))
    asig = asignacion.mapa(leer)
    datos_e = {e: _datos_empresa(ctx, e, cfg, asig) for e in EMPRESAS}
    d = datos_e[empresa]
    if not (d.ppto_all["es_global"] != 2).any():
        return None, f"no hay presupuesto de flota cargado para {esc}"
    oficial = leer("SELECT placa, numero_interno, tipo FROM mtto_placas")
    ppto_u = _ppto_del_mes(d, cfg, int(mes), asig, None)[0]
    ppto_todo = pd.concat([x.ppto_all for x in datos_e.values()], ignore_index=True)
    catalogo = L.catalogo_conceptos(ppto_todo)
    tipos = L.tipos_concepto(ppto_todo)
    reglas_db = leer("SELECT orden, patron, proveedor, concepto, confianza, observacion, activa FROM mtto_reglas ORDER BY orden")
    reglas = L.asegurar_regla_lavado(
        L.asegurar_reglas_ts(reglas_db if not reglas_db.empty else L.reglas_iniciales(catalogo), catalogo), catalogo)
    manual = _normalizar_llaves(leer("SELECT empresa, llave, concepto, texto_tipo, tercero, origen, placa FROM mtto_clasif_manual"))
    excluidos = _normalizar_llaves(leer("SELECT empresa, llave, fecha_mov, documento, tercero, texto, valor, concepto, placa, motivo, "
                                        "usuario, fecha FROM mtto_excluidos"))
    p0, p1 = int(cfg["anio"]) * 100 + 1, int(cfg["anio"]) * 100 + 12
    lin_sispo = leer("SELECT * FROM mtto_sispo_lineas WHERE periodo >= ? AND periodo <= ?", (p0, p1))
    rep_sispo = leer("SELECT empresa, periodo, cuenta, llave, gerencia, cc, codigo, sub_rubro, sub_rubro_sap, valor "
                     "FROM mtto_sispo_reemplazados WHERE periodo >= ? AND periodo <= ?", (p0, p1))
    her = leer("SELECT empresa, periodo, cuenta FROM mtto_sispo_periodo WHERE estado=?", (ESTADO_APLICACION_SIN_SAP_HEREDADA,))
    if len(her) and len(lin_sispo):                     # igual que la pantalla: lo aplicado sin conciliar con SAP no entra
        k_her = {(r.empresa, int(r.periodo), L.cuenta_de(r.cuenta) or L.SISPO_CUENTA) for r in her.itertuples()}
        k_lin = [(e, int(p_), L.cuenta_de(c) or L.SISPO_CUENTA) for e, p_, c in zip(lin_sispo["empresa"], lin_sispo["periodo"], lin_sispo["cuenta_nombre"])]
        lin_sispo = lin_sispo[[k not in k_her for k in k_lin]]
        if len(rep_sispo):
            k_rep = [(e, int(p_), L.cuenta_de(c) or L.SISPO_CUENTA) for e, p_, c in zip(rep_sispo["empresa"], rep_sispo["periodo"], rep_sispo["cuenta"])]
            rep_sispo = rep_sispo[[k not in k_her for k in k_rep]]
    sispo_flota = L.sispo_de_cuentas(lin_sispo, rep_sispo, [L.SISPO_CUENTA])
    _, mov_todos, _ = _movimientos_maestro(datos_e, cfg, int(mes), oficial, reglas, manual, catalogo, tipos, excluidos,
                                           pool_sap=_pool_sap(datos_e), sispo=sispo_flota)
    return L.calcular(ppto_u, mov_todos[mov_todos["empresa"] == empresa], oficial, None, tipos), esc


def _S_sispo(ctx, anio: int):
    """Lo mínimo de la pantalla de Mantenimiento que necesita aplicar un SISPO (presupuesto y catálogo, placas oficiales y los genéricos de SAP
    de las dos compañías), armado sin abrir la pantalla. None si el año no es de ningún escenario."""
    esc = P.escenario_anio(anio, version_elegida())
    cfg = dict(L.ESCENARIOS[esc], escenario=esc) if esc else None
    if cfg is None:
        return None
    asig = asignacion.mapa(ctx.leer)
    datos_e = {e: _datos_empresa(ctx, e, cfg, asig) for e in EMPRESAS}
    ppto_todo = pd.concat([d.ppto_all for d in datos_e.values()], ignore_index=True)
    oficial = ctx.leer("SELECT placa, numero_interno, tipo FROM mtto_placas")
    return SimpleNamespace(ctx=ctx, sel=list(EMPRESAS), cfg=cfg, catalogo=L.catalogo_conceptos(ppto_todo),
                           registro_placas=oficial[["placa", "numero_interno"]], sap_salidas=_pool_salidas(datos_e, asig))


def _tabla_cc_fuera(f: pd.DataFrame, clave: str):
    with st.expander("Centros de costo que no cuadran", icon=":material/table_rows:"):
        st.dataframe(f.sort_values("diferencia", key=lambda x: -x.abs()), hide_index=True, width="stretch", key=clave, column_config={
            "cc": "Centro de costos", "n_sispo": st.column_config.NumberColumn("Salidas SISPO", format="%d"),
            "sap": st.column_config.NumberColumn("SAP (genérico)", format="accounting"),
            "sispo": st.column_config.NumberColumn("SISPO", format="accounting"),
            "diferencia": st.column_config.NumberColumn("Diferencia", format="accounting")})


def _cc_fuera(v: dict) -> pd.DataFrame:
    """Centros de costo de una cuenta que NO cuadran con SAP (no se aplican; su genérico queda como está), con valores en pesos."""
    cc = v.get("cc")
    if cc is None or cc.empty:
        return pd.DataFrame(columns=["cc", "n_sispo", "sap", "sispo", "diferencia"])
    f = cc[~cc["cuadra"]]
    return pd.DataFrame({"cc": f["cc"].replace("", "(sin centro)"), "n_sispo": f["n_sispo"], "sap": f["sap_c"] / 100,
                         "sispo": -f["sispo_c"] / 100, "diferencia": f["diferencia_c"] / 100})


def aplicar_sispo_guardado(ctx, empresa: str, periodo: int) -> dict:
    """Al guardar el SISPO en Administración: lo aplica de una vez en Mantenimiento y Operaciones, sin pasar por las pantallas. Hace lo mismo que
    el botón «Aplicar reclasificación» (mismas conciliaciones y validaciones): una cuenta que no cuadra con SAP no se toca y se informa; las
    salidas sin concepto quedan como PENDIENTE DE CLASIFICACIÓN. Nunca lanza: devuelve {'ok': [...], 'avisos': [...], 'errores': [...]}."""
    import operaciones as PO
    import sispo_fuente
    res = dict(ok=[], avisos=[], errores=[])
    try:
        exigir_admin(ctx)
        _asegurar_tablas(ctx)
        maestro = ctx.leer("SELECT codigo, articulo, concepto, fecha FROM mtto_sispo_ref")
        if maestro.empty:
            res["errores"].append("Mantenimiento: falta la base maestra de referencias (Administración → Mantenimiento y Operaciones → Base maestra); "
                                  "no se aplicó.")
        up = sispo_fuente.abrir(ctx.leer, empresa, int(periodo))
        S = _S_sispo(ctx, int(periodo) // 100)
        if S is None:
            res["errores"].append(f"No hay escenario presupuestal para {int(periodo) // 100}; no se aplicó.")
        if res["errores"] or up is None:
            return res
        d = L.sispo_leer(up)
        lin, info = L.sispo_filtrar(d, L.SISPO_CUENTAS)
        lin = L.sispo_placas(lin, S.registro_placas)
        lin = L.sispo_cruzar_cuentas(lin, maestro[["codigo", "articulo", "concepto"]], _catalogos_cuentas(S))
        a = dict(info=info, periodos=L.sispo_periodos(lin), empresa_probable=L.sispo_empresa_probable(lin) if len(lin) else None, original=d,
                 lin=lin)
        ev = _sispo_evaluar(S, a, empresa, int(periodo), maestro)
        if ev["bloqueos"]:
            res["errores"] += [f"Mantenimiento y Operaciones: {b}" for b in ev["bloqueos"]]
            return res
        ops = None
        try:
            a_ops = PO.sispo_analizar(ctx, up)
            ops = dict(PO=PO, a=a_ops, estado=PO.sispo_estado(ctx, empresa, int(periodo), a_ops), bloqueos=a_ops["bloqueos"])
            res["errores"] += [f"Operaciones no se guardó: {b}" for b in a_ops["bloqueos"]]
        except Exception as e:
            res["errores"].append(f"Operaciones: no pude preparar el SISPO ({e}).")
        hechas, falla_ops = _sispo_ejecutar(ctx, ev, empresa, int(periodo), getattr(up, "name", "SISPO"), ops)
        res["ok"] += hechas
        if falla_ops:
            res["errores"].append(f"Operaciones NO se guardó: {falla_ops}")
        for cta, v in ev["por"].items():
            if v["estado"] in ("No cuadra", "No cuadra por sub-rubro", "Sin genérico en SAP"):
                c = v["conc"]
                nf = len(_cc_fuera(v))
                res["avisos"].append(f"{cta}: {v['estado'].lower()} (SAP {_pesos2(c['sap_c'] / 100)} contra SISPO {_pesos2(-c['sispo_c'] / 100)}"
                                     + (f"; ninguno de los {nf} centros de costo cuadra" if v["estado"] == "No cuadra" and nf else "")
                                     + "); no se aplicó y el genérico de SAP queda como está.")
            elif v["estado"] == "Cuadra" and len(_cc_fuera(v)):
                f = _cc_fuera(v)
                res["avisos"].append(f"{cta}: se aplicó por centro de costos; {len(f)} centros no cuadran con SAP ({int(f['n_sispo'].sum())} salidas SISPO, "
                                     f"{_pesos2(f['sispo'].sum())}) y su genérico de SAP queda como está: " + ", ".join(f["cc"].astype(str).head(8))
                                     + (" …" if len(f) > 8 else "") + ".")
            elif v.get("activos_excluidos"):
                ae = v["activos_excluidos"]
                res["avisos"].append(f"{cta}: solo cuadró sin el grupo [6] - ACTIVOS FIJOS; se excluyeron {ae['n']} salidas.")
        pend = sum(ev["n_pend_cta"][c] for c, _ in ev["por_aplicar"])
        if pend:
            res["avisos"].append(f"{pend} salidas quedaron como PENDIENTE DE CLASIFICACIÓN (referencias que no están en la base maestra).")
        if not ev["por_aplicar"] and not hechas:
            res["avisos"].append("Mantenimiento: no había cuentas nuevas que aplicar (ya estaban aplicadas con este mismo archivo, o ninguna cuadra).")
    except Exception as e:
        res["errores"].append(f"No pude aplicar el SISPO automáticamente: {e}. Se puede hacer a mano en Mantenimiento.")
    return res


def _sispo_resultado(S, a: dict, archivo: str, maestro: pd.DataFrame, up=None):
    ctx = S.ctx
    lin, info = a["lin"], a["info"]
    if lin.empty:
        st.error(f"El SISPO no tiene salidas (costo con IVA negativo) en ninguna de las {len(L.SISPO_CUENTAS)} cuentas "
                 f"({info['total']} registros leídos).")
        return
    periodos = a["periodos"]
    c_e, c_p = st.columns(2)
    inferida = a["empresa_probable"]
    empresa = c_e.selectbox("Compañía del SISPO", list(EMPRESAS), index=list(EMPRESAS).index(inferida) if inferida else
                            list(EMPRESAS).index(S.sel[0]), key="mt_sispo_empresa",
                            help="Se propone según «EmpresaAgencia» del archivo; si no coincide, la aplicación no deja continuar.")
    if len(periodos) != 1:
        periodo = None
    else:
        periodo = periodos[0]
        c_p.metric("Periodo (cierre)", f"{MESES_L[periodo % 100 - 1].capitalize()} {periodo // 100}")
    ev = _sispo_evaluar(S, a, empresa, periodo, maestro)         # conciliación por cuenta + validaciones (la misma que aplica al guardar)
    por, bloqueos, n_pend_cta, reg = ev["por"], list(ev["bloqueos"]), ev["n_pend_cta"], ev["reg"]
    for cta, v in por.items():
        if v.get("activos_excluidos"):
            ae = v["activos_excluidos"]
            st.info(f"{cta}: no cuadraba con SAP incluyendo el grupo [6] - ACTIVOS FIJOS; sin él sí. Se excluyen {ae['n']} salidas por "
                    f"{_pesos2(-ae['centavos'] / 100)}.", icon=":material/info:")
    for cta in L.SAP_PREVALECE.get(empresa, ()):
        st.info(f"{cta} ({L.CODIGOS_CUENTA[cta]}) en {empresa}: no se concilia ni se reemplaza con SISPO; se conserva el desagregado de SAP "
                f"(sus movimientos «Salida de inventario» quedan como vienen, con su centro de costo y su «Denominación del objeto»).",
                icon=":material/info:")

    st.markdown("**3. Validación antes de aplicar**")
    filas = []
    for cta, v in por.items():
        c = v["conc"]
        filas.append({"Cuenta": cta, "Registros SISPO": int(reg.get(cta, 0)), "Salidas (costo < 0)": c["n_sispo"],
                      "Valor SISPO": c["sispo_c"] / 100, "Mov. SAP genéricos": c["n_sap"], "Valor SAP": c["sap_c"] / 100,
                      "Diferencia (SAP + SISPO)": c["diferencia_c"] / 100, "Pendientes": n_pend_cta[cta], "Estado": v["estado"]})
    t_cta = pd.DataFrame(filas)
    tot = {"Cuenta": "TOTAL", **{k: t_cta[k].sum() for k in t_cta.columns if k not in ("Cuenta", "Estado")}, "Estado": ""}
    t_cta = pd.concat([t_cta, pd.DataFrame([tot])], ignore_index=True)
    st.dataframe(t_cta, hide_index=True, width="stretch", column_config={
        "Registros SISPO": st.column_config.NumberColumn(format="%d"), "Salidas (costo < 0)": st.column_config.NumberColumn(format="%d"),
        "Mov. SAP genéricos": st.column_config.NumberColumn(format="%d"), "Pendientes": st.column_config.NumberColumn(format="%d"),
        "Valor SISPO": st.column_config.NumberColumn(format="accounting"), "Valor SAP": st.column_config.NumberColumn(format="accounting"),
        "Diferencia (SAP + SISPO)": st.column_config.NumberColumn(format="accounting")})
    st.caption("SAP carga estas salidas con signo positivo (costo) y SISPO las trae negativas (salida de inventario): cada cuenta concilia "
               "SAP contra −SISPO, con tolerancia de redondeo de hasta $1. Los valores quedan con el signo de SAP. El TOTAL suma todas las cuentas, "
               "incluso las que no se pueden aplicar.")
    st.dataframe(pd.DataFrame([
        ("Total de registros SISPO", f"{info['total']:,}".replace(",", ".")),
        (f"Registros de las {len(L.SISPO_CUENTAS)} cuentas", f"{info['en_cuenta']:,}".replace(",", ".")),
        ("Registros de otras cuentas (no se tocan)", (", ".join(f"{k}: {v}" for k, v in info["otras_cuentas"].items()) or "ninguno")),
        ("Salidas (Costo Total Con IVA negativo)", f"{info['negativos']:,}".replace(",", ".")),
        ("Devoluciones y reversiones (entradas, se descuentan)", f"{info['devoluciones']:,} ({_pesos2(info['devoluciones_centavos'] / 100)})".replace(",", ".")),
        ("Referencias distintas (en las salidas filtradas)", f"{lin.loc[lin['codigo'] != '', 'codigo'].nunique():,}".replace(",", ".")),
        ("Referencias encontradas en la base maestra", f"{lin.loc[lin['concepto'] != L.PENDIENTE, 'codigo'].nunique():,}".replace(",", ".")),
        ("Referencias pendientes de clasificación", f"{lin.loc[(lin['concepto'] == L.PENDIENTE) & (lin['codigo'] != ''), 'codigo'].nunique():,} "
                                                    f"({sum(n_pend_cta.values()):,} salidas)".replace(",", ".")),
        (f"Placas identificadas ({L.SISPO_CUENTA})", f"{lin.loc[(lin['cuenta'] == L.SISPO_CUENTA) & (lin['placa'] != L.SIN_PLACA), 'placa'].nunique():,}"
                                                     .replace(",", ".")),
    ], columns=["Indicador", "Valor"]), hide_index=True, width="stretch")

    # ---- qué pasa con cada cuenta que no se puede aplicar
    for cta, v in por.items():
        if v["estado"] == "Cuadra" and len(_cc_fuera(v)):
            f = _cc_fuera(v)
            st.warning(f"{cta}: se aplica por centro de costos. {len(f)} centros no cuadran con SAP ({int(f['n_sispo'].sum())} salidas, "
                       f"{_pesos2(f['sispo'].sum())} en SISPO): esas salidas no se aplican y el genérico de SAP de esos centros queda como está.",
                       icon=":material/warning:")
            _tabla_cc_fuera(f, f"mt_cc_{cta}")
        elif v["estado"] == "No cuadra":
            c = v["conc"]
            f = _cc_fuera(v)
            st.error(f"{cta}: ningún centro de costos cuadra con SAP (en total, SAP {_pesos2(c['sap_c'] / 100)} contra SISPO "
                     f"{_pesos2(-c['sispo_c'] / 100)}; diferencia {_pesos2(c['diferencia_c'] / 100)}). No se aplica hasta resolverlo; el genérico de "
                     "SAP queda como está.", icon=":material/error:")
            if len(f):
                _tabla_cc_fuera(f, f"mt_cc_{cta}")
        elif v["estado"] == "No cuadra por sub-rubro":
            st.error(f"{cta}: el total cuadra, pero SAP tiene el genérico en más de un sub-rubro del presupuesto y el reparto por centro de coste "
                     "no deja cada uno igual; aplicarlo cambiaría el presupuesto ejecutado de esos sub-rubros. No se aplica.", icon=":material/error:")
            st.dataframe(v["destinos"].assign(sap=lambda t: t["sap_c"] / 100, sispo=lambda t: t["sispo_c"] / 100,
                                              diferencia=lambda t: t["diferencia_c"] / 100)[["codigo", "sub_rubro", "sap", "sispo", "diferencia"]],
                         hide_index=True, width="stretch")
        elif v["estado"] == "Sin genérico en SAP":
            st.warning(f"{cta}: SISPO trae {v['conc']['n_sispo']} salidas por {_pesos2(-v['conc']['sispo_c'] / 100)}, pero no encontré en SAP "
                       f"movimientos «Salida de inventario» de esa cuenta, compañía y mes. No hay con qué conciliar: no se aplica.", icon=":material/warning:")
        elif v["estado"] == "Sin salidas en SISPO" and (reg.get(cta, 0) or v["conc"]["n_sap"]):
            st.warning(f"{cta}: SISPO trae {int(reg.get(cta, 0))} registros pero ninguno con costo negativo"
                       + (f", y SAP tiene {_pesos2(v['conc']['sap_c'] / 100)} como genérico sin detalle. No se aplica." if v["conc"]["n_sap"] else ". No hay nada que reclasificar."),
                       icon=":material/warning:")
    with st.expander("Distribución de valores por cuenta y concepto", icon=":material/stacked_bar_chart:", expanded=True):
        st.dataframe(L.sispo_distribucion(lin, por_cuenta=True), hide_index=True, width="stretch", column_config={
            "cuenta": "Cuenta", "concepto": "Concepto", "lineas": st.column_config.NumberColumn("Salidas", format="%d"),
            "referencias": st.column_config.NumberColumn("Referencias", format="%d"),
            "placas": st.column_config.NumberColumn("Placas", format="%d"),
            "valor": st.column_config.NumberColumn("Valor SISPO", format="accounting")})
    pend = L.sispo_pendientes(lin)
    if len(pend):
        pv = pend["Valor SISPO"].sum()
        st.warning(f"{len(pend)} referencias ({sum(n_pend_cta.values())} salidas, {_pesos2(pv)}) quedan como PENDIENTE DE CLASIFICACIÓN: no están "
                   "en la base maestra o su concepto pertenece a otra cuenta; no se asignan por aproximación. El Excel trae las mismas columnas "
                   "de la base maestra (más la cuenta): complétalo con el concepto, cárgalo arriba y usa «Reasignar conceptos».",
                   icon=":material/rule:")
        st.download_button("Descargar referencias pendientes", excel_hojas({"Pendientes": pend}), f"referencias_pendientes_{periodo or ''}.xlsx",
                           icon=":material/download:", key="mt_sispo_dl_pend")
    sinp = lin[(lin["cuenta"] == L.SISPO_CUENTA) & (lin["placa"] == L.SIN_PLACA)]
    if len(sinp):
        with st.expander(f"Salidas de {L.SISPO_CUENTA} sin placa identificada ({len(sinp)})", icon=":material/help:"):
            g = sinp.groupby(["centro_costo", "placa_estado"]).agg(salidas=("id_kardex", "size"), valor=("costo_con_iva", "sum")).reset_index()
            st.dataframe(g, hide_index=True, width="stretch", column_config={"valor": st.column_config.NumberColumn(format="accounting")})
            st.caption("Los códigos de centro de costos (DB…) no se toman como placa. Se conservan en «SIN PLACA IDENTIFICADA» y se "
                       "pueden revisar con quien administra la base de placas.")

    # ---- aplicar
    st.markdown("**4. Aplicar**")
    por_aplicar, plan = ev["por_aplicar"], ev["plan"]
    if plan:
        st.dataframe(pd.DataFrame(plan, columns=["Cuenta", "Acción", "Aplicada antes"]), hide_index=True, width="stretch")
    else:
        st.info("Ninguna cuenta está lista para aplicar (ver los avisos de arriba).", icon=":material/info:")
    ops = None if bloqueos else _sispo_operaciones(S, up, empresa, periodo)       # mismo archivo, mismo botón
    for b in bloqueos:
        st.error(b, icon=":material/block:")
    pend_a_aplicar = sum(n_pend_cta[c] for c, _ in por_aplicar)
    ok_pend = True
    if pend_a_aplicar:
        ok_pend = st.checkbox(f"Confirmo aplicar dejando {pend_a_aplicar} salidas como PENDIENTE DE CLASIFICACIÓN", key="mt_sispo_ok_pend")
    ops_hacer = bool(ops) and ops["estado"] != "igual" and not ops["bloqueos"]
    n_mtto = len(por_aplicar) if ok_pend else 0              # sin confirmar los pendientes, Mantenimiento no se aplica
    etiqueta = (f"Aplicar reclasificación ({n_mtto} cuenta{'s' if n_mtto != 1 else ''}" + (" + Operaciones)" if ops_hacer else ")"))
    listo = (bool(por_aplicar) and ok_pend) or ops_hacer
    if st.button(etiqueta, key="mt_sispo_aplicar", type="primary", icon=":material/done_all:", disabled=bool(bloqueos) or not listo):
        hechas, falla_ops = _sispo_ejecutar(ctx, ev, empresa, periodo, archivo, ops if ops_hacer else None, con_mtto=ok_pend)
        if falla_ops:
            st.session_state["_mt_sispo_msg"] = ("error", ("Aplicado en Mantenimiento: " + ("; ".join(hechas) if hechas else "nada nuevo")
                                                           + f". Operaciones NO se guardó: {falla_ops}"))
        else:
            st.session_state["_mt_sispo_msg"] = ("ok", "Aplicado en: " + "; ".join(hechas) + ". Flota, Maquinaria y Reparaciones locativas se ven en sus "
                                                 "pestañas; el detalle de todas las cuentas está en «Periodos aplicados».")
        st.rerun()


def _sispo_periodos(S, maestro: pd.DataFrame):
    """Periodos y cuentas ya aplicados: estado vigente de la conciliación, trazabilidad, reasignación de conceptos y reversión."""
    ctx = S.ctx
    ap = ctx.leer("SELECT empresa, periodo, cuenta, archivo, usuario, fecha, n_lineas, n_pendientes, valor_sispo, valor_sap, diferencia, estado, "
                  "n_reemplazados FROM mtto_sispo_periodo ORDER BY periodo DESC, empresa, cuenta")
    st.markdown("**5. Periodos aplicados**")
    if ap.empty:
        st.caption("Aún no se ha aplicado ningún periodo.")
        return
    ap["cuenta"] = ap["cuenta"].map(lambda x: L.cuenta_de(x) or L.SISPO_CUENTA)
    vigente = []
    for r in ap.itertuples():
        sap = L.sispo_sap_generico(S.sap_salidas, r.empresa, r.periodo, r.cuenta) if r.periodo // 100 == int(S.cfg["anio"]) else None
        actual = None if sap is None else round(float(pd.to_numeric(sap["valor"], errors="coerce").fillna(0).sum()), 2) if len(sap) else 0.0
        # los movimientos reemplazados ya no están en las pantallas, pero sap_salidas es el original de SAP
        vigente.append("Año distinto al escenario: no verificable" if actual is None else
                       "⚠ Aplicado sin conciliar con SAP (prueba anterior): revierte la cuenta y vuelve a aplicarla"
                       if r.estado == ESTADO_APLICACION_SIN_SAP_HEREDADA else
                       ("✔ Vigente" if abs(actual - r.valor_sap) < 0.005 else f"⚠ SAP cambió: hoy {_pesos2(actual)}"))
    t = ap.assign(**{"Conciliación vigente": vigente})
    st.dataframe(t, hide_index=True, width="stretch", column_config={
        "empresa": "Compañía", "periodo": st.column_config.NumberColumn("Periodo", format="%d"), "cuenta": "Cuenta", "archivo": "Archivo",
        "usuario": "Usuario", "fecha": "Aplicado", "n_lineas": st.column_config.NumberColumn("Salidas", format="%d"),
        "n_pendientes": st.column_config.NumberColumn("Pendientes", format="%d"),
        "valor_sispo": st.column_config.NumberColumn("Valor SISPO", format="accounting"),
        "valor_sap": st.column_config.NumberColumn("Valor SAP", format="accounting"),
        "diferencia": st.column_config.NumberColumn("Diferencia", format="accounting"), "estado": "Estado",
        "n_reemplazados": st.column_config.NumberColumn("Mov. SAP reemplazados", format="%d")})
    st.download_button("Descargar histórico SISPO (todos los periodos aplicados)", lambda: _excel_historico_sispo(ctx),
                       "historico_sispo.xlsx", icon=":material/download:", key="mt_sispo_dl_historico",
                       help="Excel con todo el SISPO aplicado hasta hoy (todas las compañías, periodos y cuentas). Se arma desde la base en el "
                            "momento de descargar, así que cada periodo que apliques queda incluido.")
    opciones = [f"{r.empresa} · {r.periodo} · {r.cuenta}" for r in ap.itertuples()]
    elegido = st.selectbox("Periodo y cuenta a gestionar", opciones, key="mt_sispo_gestion")
    emp, per, cta = elegido.split(" · ", 2)
    per = int(per)
    lin = ctx.leer("SELECT * FROM mtto_sispo_lineas WHERE empresa=? AND periodo=?", (emp, per))
    lin["cuenta_nombre"] = lin["cuenta_nombre"].map(lambda x: L.cuenta_de(x) or L.SISPO_CUENTA)
    gen = ctx.leer("SELECT cuenta, generico FROM mtto_sispo_periodo WHERE empresa=? AND periodo=?", (emp, per))
    gen = {(L.cuenta_de(r.cuenta) or L.SISPO_CUENTA): str(r.generico) for r in gen.itertuples()}
    traza = pd.concat([L.sispo_filas_trazabilidad(g.assign(cuenta=c), per, "Conciliado", gen.get(c, "")) for c, g in lin.groupby("cuenta_nombre")],
                      ignore_index=True) if len(lin) else pd.DataFrame()
    lin_c = lin[lin["cuenta_nombre"] == cta]
    with st.expander(f"Detalle aplicado · {cta} · {per}", icon=":material/stacked_bar_chart:", expanded=False):
        dist = L.sispo_distribucion(lin_c.assign(centavos=lin_c["costo_con_iva"].map(L.centavos), cuenta=cta))
        st.dataframe(dist.assign(valor=-dist["valor"]), hide_index=True, width="stretch", column_config={
            "concepto": "Concepto", "lineas": st.column_config.NumberColumn("Salidas", format="%d"),
            "referencias": st.column_config.NumberColumn("Referencias", format="%d"), "placas": st.column_config.NumberColumn("Placas", format="%d"),
            "valor": st.column_config.NumberColumn("Valor (signo SAP)", format="accounting")})
    c1, c2, c3 = st.columns(3)
    c1.download_button("Descargar trazabilidad (todas las cuentas del periodo)", excel_hojas({"Trazabilidad": traza}),
                       f"trazabilidad_sispo_{emp}_{per}.xlsx", icon=":material/download:", key="mt_sispo_dl_traza")
    if c2.button("Reasignar conceptos con la base maestra vigente", key="mt_sispo_reasignar", icon=":material/sync:",
                 help="Útil después de actualizar la base maestra: vuelve a cruzar las salidas ya aplicadas de esta cuenta sin necesitar el SISPO otra vez."):
        cambios, pend = _sispo_reasignar(ctx, emp, per, cta, maestro[["codigo", "articulo", "concepto"]], _catalogos_cuentas(S))
        st.success(f"{cambios} salidas cambiaron de concepto; quedan {pend} pendientes. Los valores no cambian.")
        st.rerun()
    ok = c3.checkbox("Confirmo revertir esta cuenta y periodo", key="mt_sispo_ok_revertir")
    if c3.button("Revertir cuenta y periodo", key="mt_sispo_revertir", icon=":material/undo:", disabled=not ok,
                 help="Quita el detalle de SISPO de esa cuenta y periodo y vuelven sus movimientos genéricos de SAP. Las demás cuentas no se tocan."):
        _sispo_revertir(ctx, emp, per, cta)
        st.success("Cuenta revertida: vuelven sus movimientos genéricos de SAP.")
        st.rerun()


# ================================================================== rubro completo: Mantenimiento y Contenedores
def _detallar_genericos(S, ejec: pd.DataFrame, empresa: str) -> pd.DataFrame:
    """Solo para el archivo de ejecución: los genéricos «Salida de inventario…» de SAP que todavía siguen en `ejec` (porque SISPO no se
    aplicó en Mantenimiento, o se aplicó solo a una parte de los centros de costo) se cambian por el detalle del SISPO GUARDADO en
    Administración, línea por línea. No exige que el SISPO esté aplicado ni clasificado: una referencia sin concepto sale como
    «PENDIENTE DE CLASIFICACIÓN» y una sin placa, como «SIN PLACA IDENTIFICADA»; el archivo trae el detalle de todos modos.
    Un centro de costo solo se reemplaza si SISPO y SAP suman lo mismo (diferencia de redondeo de hasta $1, que se lleva a la línea de
    mayor valor): así el total nunca cambia. Lo que no cuadra o no tiene SISPO guardado queda como SAP, y se avisa aparte."""
    import sispo_fuente
    if "llave" not in ejec:
        ejec = ejec.assign(llave=L.llave_movimiento(ejec.assign(empresa=empresa)))
    es_sp = ejec["sispo"].fillna(False).astype(bool) if "sispo" in ejec else pd.Series(False, index=ejec.index)
    gen = ejec[~es_sp & ejec["texto"].map(L.norm_texto).str.contains(L.SISPO_GENERICO, regex=False)]
    if gen.empty:
        return ejec
    anio, maestro = int(S.cfg["anio"]), None
    for m in sorted(pd.to_numeric(gen["mes"], errors="coerce").dropna().astype(int).unique()):
        per = anio * 100 + int(m)
        up = sispo_fuente.abrir(S.ctx.leer, empresa, per)
        if up is None:
            continue
        lin, _ = L.sispo_filtrar(L.sispo_leer(up), L.SISPO_CUENTAS)
        if lin.empty:
            continue
        p = lin["fecha"].dt.strftime("%Y%m").fillna("")
        if "cierre" in lin:
            p = lin["cierre"].where(lin["cierre"].str.fullmatch(r"\d{6}"), p)
        lin = lin[p == str(per)].copy()
        es_sp = ejec["sispo"].fillna(False).astype(bool) if "sispo" in ejec else pd.Series(False, index=ejec.index)
        lin = lin[~("Kardex " + lin["id_kardex"].astype(str)).isin(set(ejec.loc[es_sp, "documento"].astype(str)))]   # nada se cuenta dos veces
        rep = ejec[~es_sp & ejec["texto"].map(L.norm_texto).str.contains(L.SISPO_GENERICO, regex=False)
                   & (pd.to_numeric(ejec["mes"], errors="coerce") == m)].copy()
        rep = rep.assign(empresa=empresa, cuenta=L.cuenta_sap(rep))
        rep = rep[rep["cuenta"].notna()]
        if lin.empty or rep.empty:
            continue
        if "gerencia" not in rep:
            rep["gerencia"] = ""
        kl = pd.Series(list(zip(lin["cuenta"], lin["cc_codigo"].fillna("").astype(str).str.strip().str.upper())), index=lin.index)
        kr = pd.Series(list(zip(rep["cuenta"], rep["cc"].fillna("").astype(str).str.strip().str.upper())), index=rep.index)
        v = pd.Series([-L.centavos(x) for x in lin["costo_con_iva"]], index=lin.index, dtype="int64")
        sap_c = pd.Series([L.centavos(x) for x in pd.to_numeric(rep["valor"], errors="coerce").fillna(0.0)], index=rep.index).groupby(kr).sum()
        for k, objetivo in sap_c.items():
            idx = kl.index[kl == k]
            d = int(objetivo) - int(v[idx].sum()) if len(idx) else 0
            if d and L.cuadra_c(d):
                v[v[idx].abs().idxmax()] += d
        if maestro is None:
            maestro = S.ctx.leer("SELECT codigo, articulo, concepto, fecha, categoria FROM mtto_sispo_ref")
        lin = L.sispo_cruzar_cuentas(L.sispo_placas(lin, S.registro_placas), maestro, _catalogos_cuentas(S))
        lin = lin.assign(empresa=empresa, periodo=per, cuenta_nombre=lin["cuenta"], valor_sap=v / 100,
                         fecha_mov=lin["fecha"].dt.strftime("%Y-%m-%d %H:%M:%S"))
        ejec = L.sispo_superponer(ejec, lin, rep, empresa, parcial=True)
    return ejec


def _rubro(S, empresa: str, detalle_flota: bool = False):
    """Presupuesto y ejecución (sin raw) de todos los sub-rubros del rubro de la flota para UNA compañía: es la fuente común de
    la pestaña Mantenimiento, de Contenedores y del soporte de ejecución. Respeta la gerencia de quien consulta y excluye los
    movimientos eliminados. Se calcula una sola vez por pantalla.
    `detalle_flota=True` (solo el soporte de ejecución) reemplaza también los genéricos de la cuenta de la flota por el detalle de
    SISPO; las pantallas no lo piden porque la pestaña Flota ya trae ese detalle por placa y no debe contarse dos veces."""
    ck = (empresa, bool(detalle_flota))
    if ck in S.rubro_cache:
        return S.rubro_cache[ck]
    d = S.datos_e[empresa]
    flota = cargas.norm(L.SUBRUBRO_FLOTA)
    staf = d.ejec["_staf_otros"].fillna(False).astype(bool) if "_staf_otros" in d.ejec else pd.Series(False, index=d.ejec.index)
    # los códigos del rubro salen del presupuesto y de los movimientos propios de flota; los OTROS/Staf Mantenimiento no definen
    # códigos (traerían todo lo demás de su código), se agregan fila a fila
    codigos = set(d.ppto_base.loc[d.ppto_base["_sub"] == flota, "codigo"]) | set(d.ejec.loc[(d.ejec["_sub"] == flota) & ~staf, "codigo"])
    ppto = d.ppto_base[d.ppto_base["codigo"].isin(codigos)]
    ejec = d.ejec[d.ejec["codigo"].isin(codigos) | staf].copy()
    if len(ejec) and (len(S.sispo_otras[0]) or (detalle_flota and len(S.sispo_flota[0]))):
        ejec["llave"] = L.llave_movimiento(ejec.assign(empresa=empresa))
        if detalle_flota:                               # soporte: cada centro de costo que cuadre con SISPO sale con su detalle (flota incluida)
            for fuente in (S.sispo_otras, S.sispo_flota):
                ejec = L.sispo_superponer(ejec, *fuente, empresa, parcial=True)
        else:                                           # cuentas reclasificadas con SISPO (Maquinaria, Reparaciones locativas…): detalle en vez del genérico
            ejec = L.sispo_superponer(ejec, *S.sispo_otras, empresa)
    if detalle_flota and len(ejec):                      # lo que SISPO aún no reemplazó: se detalla con el SISPO guardado, aunque no esté clasificado
        ejec = _detallar_genericos(S, ejec, empresa)
    if not S.ver_todo:                                       # quien no ve todo, solo lo suyo
        ppto = ppto[asignacion.columna(ppto, S.asig) == S.ctx.usuario] if len(ppto) else ppto
        ejec = _con_gerencia(ejec, S.asig)
        ejec = ejec[ejec["gerencia"] == S.ctx.usuario]
    if len(ejec):
        ejec["llave"] = L.llave_movimiento(ejec.assign(empresa=empresa))
        ejec = ejec[~ejec["llave"].isin(set(S.excluidos["llave"]))]
    if empresa in L.EMPRESAS_SIN_CONTENEDORES:                # SM no tiene Contenedores: nada de eso entra a su Mantenimiento ni a su soporte
        ec_, pc_ = L.es_contenedor(ejec["sub_rubro"]) if len(ejec) else pd.Series(dtype=bool), L.es_contenedor(ppto["sub_rubro"]) if len(ppto) else pd.Series(dtype=bool)
        S.contenedores_omitidos[empresa] = (int(pc_.sum()), int(ec_.sum()), float(ejec.loc[ec_, "valor"].sum()) if len(ejec) else 0.0)
        ppto, ejec = (ppto[~pc_] if len(ppto) else ppto), (ejec[~ec_] if len(ejec) else ejec)
    S.rubro_cache[ck] = (ppto, ejec)
    return S.rubro_cache[ck]


def _rubro_sel(S):
    """El rubro de las compañías elegidas, sumado."""
    partes = [_rubro(S, e) for e in S.sel]
    return (pd.concat([p for p, _ in partes], ignore_index=True), pd.concat([x for _, x in partes], ignore_index=True))


def _fila_total_df(t: pd.DataFrame, col: str, nombre: str = "Total") -> pd.DataFrame:
    """Agrega una fila de total (presupuesto, ejecutado y movimientos sumados; saldo, % y estado recalculados)."""
    base = t[[col, "presupuesto", "ejecutado", "movimientos"]].copy()
    base.loc[len(base)] = {col: nombre, "presupuesto": base["presupuesto"].sum(), "ejecutado": base["ejecutado"].sum(),
                           "movimientos": int(base["movimientos"].sum())}
    return L.con_metricas(base)[[col, "presupuesto", "ejecutado", "saldo", "pct", "estado", "movimientos"]]


def _conciliacion_ts(S):
    """Tecnomecánica y SOAT contra SAP (columna «BASE GASTOS EXPLOTACIO»): (resumen, detalle) del período elegido. La diferencia debe ser $0;
    si no, se descompone en causas y lo que quede sin explicar se señala. Nada se ajusta para forzar la coincidencia."""
    rep_ = S.sispo_flota[1]
    llaves_rep = set(rep_["llave"]) if len(rep_) else set()
    pool = S.sap_pool[S.sap_pool["empresa"].isin(S.sel)] if len(S.sap_pool) else S.sap_pool
    return L.conciliar_ts(pool, S.mov_todos[S.mov_todos["empresa"].isin(S.sel)], S.mov_excl, llaves_rep, L.desde_mes(S.cfg), S.hasta_mes)


def _mostrar_conciliacion_ts(S):
    resumen, detalle = _conciliacion_ts(S)
    titulo_tarjeta("Tecnomecánica y SOAT · SAP vs ejecución", f"{S.hasta} · SAP = columna «BASE GASTOS EXPLOTACIO» · la diferencia debe ser $0")
    if resumen.empty:
        st.info("No hay movimientos de SAP en el período.")
        return
    nc = st.column_config.NumberColumn
    st.dataframe(resumen, hide_index=True, width="stretch", column_config={
        "empresa": "Compañía", "concepto": "Concepto", "movimientos_sap": nc("Mov. SAP", format="%d"), "total_sap": nc("Total SAP", format="accounting"),
        "movimientos_ejecucion": nc("Mov. ejecución", format="%d"), "total_ejecucion": nc("Total ejecución", format="accounting"),
        "diferencia": nc("Diferencia", format="accounting"), "perdidos": nc("No llegaron", format="%d"),
        "excluidos_a_mano": nc("Excluidos a mano", format="%d"), "reemplazados_sispo": nc("Reemplazados SISPO", format="%d"),
        "reclasificados_a_otro_concepto": nc("A otro concepto", format="%d"), "no_marcados_en_sap": nc("Solo por texto/mano", format="%d"),
        "duplicados": nc("Duplicados", format="%d"), "pendientes": nc("Pendientes", format="%d"),
        "sin_correspondencia_sispo": nc("Sin SISPO", format="%d"), "sin_explicar": nc("Sin explicar", format="accounting")})
    st.caption("SISPO no trae SOAT ni Tecnomecánica (no son salidas de inventario): estos movimientos conservan su valor de SAP y no pasan por la "
               "reclasificación de SISPO; «Sin SISPO» es informativo.")
    if len(detalle):
        cols = [c for c in ("motivo", "concepto_ts", "empresa", "fecha", "documento", "tercero", "texto", "valor") if c in detalle]
        st.dataframe(detalle[cols], hide_index=True, width="stretch")


def _control_staf(S):
    """Control (solo administrador) de las líneas de SAP con clase de coste OTROS y objeto «Staf Mantenimiento», que se suman a
    «Flota y Equipo de transporte» y por tanto salen en el soporte de ejecución. Muestra, por compañía y mes, cuántas hay y cuánto
    suman; y si no hay ninguna, qué se encontró parecido."""
    if not S.ctx.es_admin:
        return
    filas, parecidas = [], []
    for e in S.sel:
        d = S.datos_e[e]
        x = d.ejec[d.ejec["_staf_otros"].fillna(False).astype(bool)] if "_staf_otros" in d.ejec else d.ejec.iloc[0:0]
        en_informe = _rubro(S, e)[1]
        en_informe = en_informe[en_informe["_staf_otros"].fillna(False).astype(bool)] if "_staf_otros" in en_informe and len(en_informe) else en_informe.iloc[0:0]
        for mes, g in x.groupby("mes"):
            filas.append({"Compañía": e, "Mes": MESES_L[int(mes) - 1].capitalize() if 1 <= int(mes) <= 12 else str(mes),
                          "Líneas en SAP": len(g), "Valor en SAP": float(g["valor"].sum()),
                          "Líneas en el informe": int((en_informe["mes"] == mes).sum()) if len(en_informe) else 0,
                          "Valor en el informe": float(en_informe.loc[en_informe["mes"] == mes, "valor"].sum()) if len(en_informe) else 0.0})
        if x.empty:
            cerca = d.ejec[d.ejec["cc_nombre"].map(L._canon).str.contains("STAF", regex=False)] if "cc_nombre" in d.ejec and len(d.ejec) else d.ejec.iloc[0:0]
            for (cl, ob), g in cerca.groupby([cerca["cuenta_nombre"].fillna(""), cerca["cc_nombre"].fillna("")]):
                parecidas.append({"Compañía": e, "Denom.clase de coste": cl, "Denominación del objeto": ob, "Líneas": len(g), "Valor": float(g["valor"].sum())})
    with st.expander("Control: OTROS · Staf Mantenimiento incluidos en Flota", icon=":material/fact_check:"):
        st.caption("Líneas de SAP con «Denom.clase de coste» = OTROS y «Denominación del objeto» = Staf Mantenimiento. Se suman a «Flota y "
                   "Equipo de transporte» (Resumen, pestaña Flota y soporte de ejecución). No traen placa ni presupuesto.")
        if filas:
            df = pd.DataFrame(filas)
            st.dataframe(df, hide_index=True, width="stretch", height=40 + 35 * (len(df) + 1),
                         column_config={c: st.column_config.NumberColumn(c, format="accounting") for c in ("Valor en SAP", "Valor en el informe")})
        else:
            st.warning("No se encontró ninguna línea con clase de coste OTROS y objeto Staf Mantenimiento en la ejecución cargada.")
        if parecidas:
            st.caption("Líneas con «Staf» en el objeto pero con otra clase de coste (no se incluyen):")
            st.dataframe(pd.DataFrame(parecidas), hide_index=True, width="stretch", height=40 + 35 * (len(parecidas) + 1))
        if not filas:                                   # diagnóstico: qué trae realmente la base de ejecución cargada
            st.caption("Diagnóstico de la ejecución cargada (sin filtros de código ni de rubro):")
            meses_, otros_ = [], []
            for e in S.sel:
                meses_.append(S.ctx.leer("SELECT empresa, mes, COUNT(*) AS lineas, SUM(valor) AS valor FROM ejecucion WHERE anio=? AND empresa=? "
                                         "GROUP BY empresa, mes ORDER BY mes", (int(S.cfg["anio"]), e)))
                otros_.append(S.ctx.leer(
                    "SELECT empresa, mes, cuenta_nombre, sub_rubro, cc_nombre, codigo, COUNT(*) AS lineas, SUM(valor) AS valor FROM ejecucion "
                    "WHERE anio=? AND empresa=? AND (UPPER(COALESCE(cuenta_nombre,'')) LIKE '%OTRO%' OR UPPER(COALESCE(sub_rubro,'')) LIKE '%OTRO%') "
                    "GROUP BY empresa, mes, cuenta_nombre, sub_rubro, cc_nombre, codigo ORDER BY mes, valor DESC", (int(S.cfg["anio"]), e)))
            m_ = pd.concat(meses_, ignore_index=True)
            st.caption("Líneas de SAP cargadas por compañía y mes:")
            st.dataframe(m_, hide_index=True, width="stretch", height=40 + 35 * (len(m_) + 1))
            o_ = pd.concat(otros_, ignore_index=True)
            if o_.empty:
                st.caption("No hay ninguna línea cuya clase de coste o sub-rubro contenga «OTRO».")
            else:
                st.caption("Líneas cuya clase de coste o sub-rubro contiene «OTRO» (con su objeto y código):")
                st.dataframe(o_.head(60), hide_index=True, width="stretch", height=380)


def _genericos_sin_reemplazar(S, empresa: str, mes: int) -> pd.DataFrame:
    """Movimientos genéricos «Salida de inventario…» de SAP que SIGUEN en el soporte de `empresa` hasta `mes` (SISPO no los reemplazó), por
    mes, cuenta y centro de coste, con el motivo. No sustituye nada: solo identifica las inconsistencias antes de descargar. Vacío = todo
    lo que SAP tenía como salida de inventario ya está reemplazado por el detalle de SISPO."""
    import sispo_fuente
    cols = ["Mes", "Cuenta", "Centro de coste", "Movimientos SAP", "Valor SAP", "Motivo"]
    ejec = _rubro(S, empresa, detalle_flota=True)[1]
    if ejec.empty:
        return pd.DataFrame(columns=cols)
    es_sp = ejec["sispo"].fillna(False).astype(bool) if "sispo" in ejec else pd.Series(False, index=ejec.index)
    gen = ejec[~es_sp & ejec["texto"].map(L.norm_texto).str.contains(L.SISPO_GENERICO, regex=False)
               & (pd.to_numeric(ejec["mes"], errors="coerce") <= mes)].copy()
    if gen.empty:
        return pd.DataFrame(columns=cols)
    gen["_cta"] = L.cuenta_sap(gen).fillna("(sin cuenta de SISPO)")
    gen["_cc"] = gen["cc"].fillna("").astype(str).str.strip().str.upper() if "cc" in gen else ""
    guardados = {(r.empresa, int(r.periodo)) for r in sispo_fuente.listar(S.ctx.leer).itertuples()}
    aplicadas = {(int(r.periodo), L.cuenta_de(r.cuenta) or L.SISPO_CUENTA)
                 for r in S.ctx.leer("SELECT periodo, cuenta FROM mtto_sispo_periodo WHERE empresa=?", (empresa,)).itertuples()}
    filas = []
    for (m_, cta, cc), g in gen.groupby([pd.to_numeric(gen["mes"]).astype(int), "_cta", "_cc"]):
        per = int(S.cfg["anio"]) * 100 + int(m_)
        if (empresa, per) not in guardados and not any(p == per for p, _ in aplicadas):
            motivo = "No hay SISPO de este mes"
        elif (per, cta) not in aplicadas:
            motivo = "SISPO de la cuenta sin aplicar (no cuadra con SAP o falta aplicarlo)"
        else:
            motivo = "El centro de coste no cuadra entre SAP y SISPO (más de $1 de diferencia)"
        filas.append((f"{MESES_L[int(m_) - 1].capitalize()} {S.cfg['anio']}", cta, cc, len(g), float(pd.to_numeric(g["valor"], errors="coerce").sum()), motivo))
    return pd.DataFrame(filas, columns=cols)


def _con_mes(S, mes: int):
    """La misma vista de la página pero para otro período: `mes` = 0 es el acumulado (desde el inicio del escenario hasta el último mes con
    ejecución); un número es solo ese mes. El presupuesto sigue siendo el del escenario; solo cambia el recorte de la ejecución."""
    if mes == S.sel_mes:
        return S
    cfg = {k: v for k, v in S.cfg.items() if k != "desde"}
    if mes:
        cfg["desde"] = mes
    hasta_mes = mes or S.ult
    return SimpleNamespace(**{**vars(S), "cfg": cfg, "hasta_mes": hasta_mes, "sel_mes": mes,
                              "hasta": texto_periodo(L.desde_mes(cfg), hasta_mes, cfg["anio"])})


def _descarga_soporte(S0):
    """«Archivo de ejecución» (Excel por compañía) del mes que se elija aquí: por defecto, el período de la página. Un mes = solo ese mes;
    acumulado = desde el inicio del escenario hasta el último mes con ejecución. Es la única descarga de la página."""
    m0, m1 = S0.cfg["meses"]
    opciones = ["pagina", 0, *range(m0, m1 + 1)]
    with st.container(key="mt_card_soporte"):
        titulo_tarjeta("Archivo de ejecución", "Excel por compañía · elige el mes del archivo")
        c_mes, _ = st.columns([1, 2])
        elegido = c_mes.selectbox("Mes del archivo", opciones, key=f"mt_mes_archivo_{S0.escenario}",
                                  format_func=lambda m: f"Igual que la página ({S0.hasta})" if m == "pagina"
                                  else (f"Acumulado a {MESES_L[S0.ult - 1]}" if m == 0 else MESES_L[m - 1].capitalize()),
                                  help="El archivo se genera con el mes elegido, sin cambiar lo que ves en la página.")
        S = S0 if elegido == "pagina" else _con_mes(S0, elegido)
        unico = L.desde_mes(S.cfg) > S.cfg["meses"][0]           # se eligió un solo mes
        st.caption(f"Ejecución {S.hasta} · mismas cifras que la página para ese período.")
        for e in S.sel:                                   # inconsistencias SAP vs SISPO: se avisan, no se corrigen solas
            pend = _genericos_sin_reemplazar(S, e, S.hasta_mes)
            if len(pend):
                st.warning(f"{e}: {len(pend)} grupos de «Salida de inventario» de SAP siguen sin reemplazar por SISPO "
                           f"({_pesos2(pend['Valor SAP'].sum())}); el archivo los trae tal como están en SAP. Detalle en Administración.",
                           icon=":material/rule:")
        cols_dl = st.columns(len(S.sel))
        for cdl, e in zip(cols_dl, S.sel):
            pe_, ee_ = _rubro(S, e)
            if len(ee_) and not (pd.to_numeric(ee_["mes"], errors="coerce") >= L.desde_mes(S.cfg)).any():
                ee_ = ee_.iloc[0:0]
            vacio = pe_.empty and ee_.empty                   # sin presupuesto ni ejecución no se ofrece un archivo vacío
            if vacio:
                cdl.warning(f"{e}: sin presupuesto ni ejecución en {S.hasta}.", icon=":material/warning:")
            cdl.download_button(f"Descargar archivo de ejecución · {e}", lambda e=e: _soporte(S, e, S.hasta_mes, not unico),
                                f"{S.hasta_mes:02d}_{e}_Archivo_Ejecucion_mantenimiento.xlsx", icon=":material/download:",
                                key=f"mt_soporte_{e}", disabled=vacio,
                                help="Hoja «Resumen»: presupuesto de todos los meses y ejecución mes a mes, por sub-rubro. "
                                     "Luego una hoja por sub-rubro (Contenedores, Flota y Equipo de transporte, Reparaciones locativas, Revisión técnico mecánica…) con los movimientos "
                                     "que componen esa ejecución, con las salidas de inventario detalladas por SISPO (aunque no estén clasificadas).")


def _tab_mantenimiento(S):
    """Resumen ejecutivo del rubro: sub-rubros, compañías y mes a mes, sin ningún movimiento a la vista."""
    ppto, ejec = _rubro_sel(S)
    t = L.tabla_subrubros(ppto, ejec, S.cfg, S.hasta_mes)
    if t.empty:
        st.info("El rubro no tiene presupuesto ni ejecución en este escenario.")
        return
    tp, te, tm = float(t["presupuesto"].sum()), float(t["ejecutado"].sum()), int(t["movimientos"].sum())
    _kpis(tp, te, tm, S.hasta, _sub_pres(S, f"{S.escenario} · rubro completo"))
    if S.placa:
        st.caption(f"El filtro de placa ({S.placa}) no cambia el rubro completo de esta pestaña; solo afecta la tabla de ámbitos de abajo.")
    with st.container(key="mt_card_rubro"):
        titulo_tarjeta("Presupuesto y ejecución por sub-rubro", f"{S.escenario} · presupuesto {'de ' + MESES_L[S.sel_mes - 1] if S.sel_mes else 'del escenario completo'} · ejecutado {S.hasta}"
                       + (" · cada sub-rubro se abre por compañía" if S.multi else "") + ". Barra: relleno = ejecutado, marca = presupuesto.")
        por_e = None
        if S.multi:
            por_e = {}
            for e in S.sel:
                pe_, ee_ = _rubro(S, e)
                por_e[e] = L.tabla_subrubros(pe_, ee_, S.cfg, S.hasta_mes)
        fs = _filas_visual(t, "sub_rubro", por_e)
        if fs:
            st.html(E.tabla_visual(fs, "Sub-rubro"))
            _participacion([(f["nombre"], f["ejecutado"]) for f in fs], "Participación de cada sub-rubro en lo ejecutado")
        with st.expander("Ver como tabla (con movimientos y estado)", icon=":material/table:"):
            _tabla(_fila_total_df(t, "sub_rubro"), 40 + 35 * (len(t) + 1))
    if S.multi:
        filas = []
        for e in S.sel:
            pe, ee = _rubro(S, e)
            te_ = L.tabla_subrubros(pe, ee, S.cfg, S.hasta_mes)
            filas.append(dict(empresa=e, presupuesto=float(te_["presupuesto"].sum()), ejecutado=float(te_["ejecutado"].sum()),
                              movimientos=int(te_["movimientos"].sum())))
        with st.container(key="mt_card_rubro_emp"):
            titulo_tarjeta("Por compañía", f"{S.escenario} · ejecutado {S.hasta}")
            tc = _fila_total_df(pd.DataFrame(filas), "empresa", "Consolidado")
            st.html(E.tabla_barras(tc[tc["empresa"] != "Consolidado"], "Compañía", "empresa", etiqueta_total="Consolidado"))
            with st.expander("Ver como tabla", icon=":material/table:"):
                _tabla(tc, 40 + 35 * len(tc))
    with st.container(key="mt_card_rubro_mes"):
        titulo_tarjeta("Mes a mes", "Presupuesto vs ejecutado del rubro (millones de pesos)")
        _grafico_ts_mensual(S, ppto, ejec)
    _descarga_soporte(S)


def _subtitulo(sel) -> str:
    cont = " · Contenedores" if any(e not in L.EMPRESAS_SIN_CONTENEDORES for e in sel) else ""
    return f"Mantenimiento · Flota y Equipo de Transporte · Tecnomecánica y SOAT{cont}: presupuesto vs ejecución · valores en pesos"


def _tab_contenedores(S):
    """Vista simple de Contenedores: cuatro indicadores, tabla mes a mes de presupuesto vs ejecutado y un gráfico."""
    ppto, ejec = _rubro_sel(S)
    es_c = lambda df: df["sub_rubro"].fillna("").astype(str).map(L.norm_texto).str.contains("CONTENEDOR")
    pc, ec = ppto[es_c(ppto)].assign(sub_rubro="Contenedores"), ejec[es_c(ejec)].assign(sub_rubro="Contenedores")
    pc = pc[(pc["mes"] >= S.m0) & (pc["mes"] <= S.m1)]
    if pc.empty and ec.empty:
        st.info(f"No hay presupuesto ni ejecución de Contenedores en {S.escenario}.", icon=":material/info:")
        return
    t = L.tabla_mensual(pc, ec, S.cfg, S.hasta_mes, "Contenedores")
    tot = t[t["mes"] == 0].iloc[0]
    n_mov = int(((ec["mes"] >= L.desde_mes(S.cfg)) & (ec["mes"] <= S.hasta_mes)).sum()) if len(ec) else 0
    _kpis(float(tot["presupuesto"]), float(tot["ejecutado"]), n_mov, S.hasta, _sub_pres(S, f"{S.escenario}"))
    vista = t.assign(Mes=t["mes"].map(lambda m: "Total" if m == 0 else f"{MESES_L[m - 1].capitalize()} {S.cfg['anio']}"))
    with st.container(key="mt_card_cont_tabla"):
        titulo_tarjeta("Contenedores · presupuesto vs ejecutado", f"{S.escenario} · ejecutado {S.hasta}")
        meses = vista[vista["mes"] != 0]
        st.html(E.tabla_visual([dict(nombre=r.Mes, presupuesto=r.presupuesto, ejecutado=r.ejecutado) for r in meses.itertuples()], "Mes"))
        st.caption("Barra: relleno = lo ejecutado, marca = lo presupuestado del mes.")
        with st.expander("Ver como tabla", icon=":material/table:"):
            st.dataframe(vista[["Mes", "presupuesto", "ejecutado", "saldo", "pct"]], hide_index=True, width="stretch",
                         height=40 + 35 * len(vista), column_config={
                             "Mes": "Mes",
                             "presupuesto": st.column_config.NumberColumn("Presupuesto asignado", format="accounting"),
                             "ejecutado": st.column_config.NumberColumn("Valor ejecutado", format="accounting"),
                             "saldo": st.column_config.NumberColumn("Saldo disponible", format="accounting"),
                             "pct": st.column_config.NumberColumn("% de ejecución", format="percent")})
    with st.container(key="mt_card_cont_graf"):
        titulo_tarjeta("Mes a mes", "Presupuesto vs valor ejecutado (millones de pesos)")
        _grafico_ts_mensual(S, pc, ec)


# ================================================================== carga de datos base (administrador)
def _columna(df: pd.DataFrame, *claves):
    for c in df.columns:
        n = L.sin_tildes(c).upper()
        if any(k in n for k in claves):
            return c
    return None


def _notas_encabezado(archivo, hoja: str) -> dict:
    """Notas (comentarios) de las celdas del encabezado de una hoja: forman parte del texto original del presupuesto."""
    try:
        archivo.seek(0)
        ws = openpyxl.load_workbook(archivo)[hoja]
        archivo.seek(0)
        return {" ".join(str(c.value).split()): " ".join(c.comment.text.split()) for c in ws[1] if c.comment and c.value}
    except Exception:
        return {}


def _admin_datos(ctx):
    exigir_admin(ctx)
    _asegurar_tablas(ctx)                 # agrega la columna `version` de Tecnomecánica/SOAT si la base es anterior
    oficial = set(ctx.leer("SELECT placa FROM mtto_placas")["placa"])
    with st.expander("Datos base · placas, presupuesto de flota, histórico y Tecnomecánica/SOAT (administrador)",
                     icon=":material/settings:"):
        _admin_placas(ctx)
        st.divider()
        st.markdown("**Por compañía.** El presupuesto, el histórico y Tecnomecánica/SOAT se cargan por separado para cada compañía; "
                    "cargar una no toca los datos de la otra.")
        pestanas = st.tabs([f"{e} · {EMPRESAS[e]}" for e in EMPRESAS])
        for tab, e in zip(pestanas, EMPRESAS):
            with tab:
                _admin_ppto_flota(ctx, e, oficial)
                _admin_historico(ctx, e)
                _admin_ts(ctx, e, oficial)


admin_datos_base = _admin_datos            # lo usa Administración


def _admin_placas(ctx):
    exigir_admin(ctx)
    st.markdown("**1. Listado oficial de placas** (único para todas las compañías)  \nExcel con las columnas PLACA, NÚMERO INTERNO y "
                "TIPO DE VEHÍCULO. Reemplaza el listado actual; las placas repetidas se unifican.")
    f = st.file_uploader("Listado de placas (.xlsx)", type=["xlsx"], key="mt_up_placas")
    if f and st.button("Guardar listado de placas", key="mt_guardar_placas"):
        df = pd.read_excel(f, dtype=str)
        c_pl, c_in, c_ti = _columna(df, "PLACA"), _columna(df, "INTERNO"), _columna(df, "TIPO")
        if not c_pl:
            st.error("No encuentro la columna PLACA.")
            return
        t = pd.DataFrame({"placa": df[c_pl].map(L.norm_placa),
                          "numero_interno": df[c_in].str.strip() if c_in else None,
                          "tipo": df[c_ti].str.strip() if c_ti else None})
        t = t[t["placa"] != ""]
        n_filas = len(t)
        t = t.assign(numero_interno=t["numero_interno"].map(lambda x: "" if pd.isna(x) else L._como_texto(x).strip()))
        incons = L.inconsistencias_maestro(t)           # antes de unificar: una placa con dos N° internos se conservaría solo con el primero
        t = t.groupby("placa", sort=False).agg("first").reset_index()
        ctx.con.execute("DELETE FROM mtto_placas")
        insertar_por_lotes(ctx, "mtto_placas(placa, numero_interno, tipo)",
                            [(r.placa, r.numero_interno if pd.notna(r.numero_interno) else "",
                              r.tipo if pd.notna(r.tipo) else "") for r in t.itertuples(index=False)])
        ctx.con.commit()
        ctx.registrar_carga(ctx.usuario, "Placas flota", f.name, f"{len(t)} placas únicas de {n_filas} filas"
                            + (f"; {len(incons)} inconsistencias placa / N° interno" if len(incons) else ""))
        st.session_state["mt_placas_incons"] = incons
        st.success(f"{len(t)} placas únicas guardadas ({n_filas - len(t)} filas repetidas unificadas).")
        st.rerun()
    previa = st.session_state.get("mt_placas_incons")     # lo detectado al cargar (una placa con dos N° internos se guarda solo con el primero)
    incons = L.inconsistencias_maestro(ctx.leer("SELECT placa, numero_interno FROM mtto_placas"))
    if previa is not None and len(previa):
        incons = pd.concat([incons, previa], ignore_index=True).drop_duplicates()
    if incons.empty:
        st.caption("Maestro de placas: cada N° interno corresponde a una sola placa y cada placa a un solo N° interno.")
    else:
        st.warning(f"El maestro tiene {len(incons)} inconsistencias entre PLACA y NÚMERO INTERNO. Mientras no se corrijan, esos N° internos "
                   "NO se usan para asignar placa (los movimientos quedan pendientes de identificación).", icon=":material/warning:")
        st.dataframe(incons.rename(columns={"problema": "Problema", "numero_interno": "N° interno", "placa": "Placa", "detalle": "Efecto"}),
                     hide_index=True, width="stretch")


def _hoja_sugerida(cfg: dict, hojas: list) -> str | None:
    """Hoja del libro que corresponde a un escenario: la que lleva el nombre de la versión («Inicial», «4+8», «8+4»); si no, la del año
    solo para la 8+4 y el año siguiente (así un libro de una sola hoja «2026» no se carga como las tres versiones)."""
    v = cfg.get("version")
    if v:
        clave = v.upper().replace(" ", "")
        por_nombre = next((h for h in hojas if clave in str(h).upper().replace(" ", "")), None)
        if por_nombre:
            return por_nombre
    return cfg["hoja"] if cfg["hoja"] in hojas else None


def _admin_ppto_flota(ctx, empresa, oficial):
    exigir_admin(ctx)
    st.markdown(f"**2. Presupuesto de la flota · {empresa}**  \nExcel con una hoja por presupuesto (Inicial, 4+8, 8+4 de 2026 e Inicial 2027; cada fila un "
                "vehículo y cada columna un concepto; las filas sin placa son conceptos generales). Se transforma a "
                "formato largo, conserva el texto original (encabezado y notas de celda) y solo se guarda si la suma "
                f"coincide con el total del archivo. Reemplaza el escenario cargado para {empresa}.")
    g = st.file_uploader("Presupuesto de la flota (.xlsx)", type=["xlsx"], key=f"mt_up_ppto_{empresa}")
    if not g:
        return
    xl = pd.ExcelFile(g)
    listos = {}
    for esc, cfg in L.ESCENARIOS.items():
        opciones = ["(no cargar)"] + xl.sheet_names
        sugerida = _hoja_sugerida(cfg, xl.sheet_names)
        hoja = st.selectbox(f"Hoja para «{esc}»", opciones, key=f"mt_hoja_{esc}_{empresa}",
                            index=opciones.index(sugerida) if sugerida in opciones else 0)
        if hoja == "(no cargar)":
            continue
        try:
            largo, info = L.leer_presupuesto_hoja(xl.parse(hoja), _notas_encabezado(g, hoja))
        except ValueError as e:
            st.error(f"{esc}: {e}")
            continue
        ok = abs(info["dif_total"]) < 1 and not info["filas_que_no_cuadran"] and not info["conceptos_que_no_cuadran"]
        (st.success if ok else st.error)(
            f"**{esc}** (hoja {hoja}): {info['n_placas']} vehículos, {info['n_globales']} conceptos generales, "
            f"{info['n_conceptos']} columnas de concepto. Total del archivo {E.pesos(info['total_archivo'] or info['total_filas'])} · "
            f"transformado {E.pesos(info['total_transformado'])}.")
        if info["duplicadas"]:
            st.warning("Placas repetidas en el archivo: " + ", ".join(info["duplicadas"]))
        fuera = [p for p in info["placas"] if p not in oficial]
        if fuera:
            st.warning("Placas del presupuesto que no están en el listado oficial (se cargan igual, pero sus "
                       "movimientos no se podrán identificar solos): " + ", ".join(fuera))
        if ok:
            listos[esc] = largo
    if listos and st.button(f"Guardar presupuesto de la flota · {empresa}", key=f"mt_guardar_ppto_{empresa}", icon=":material/save:"):
        for esc, largo in listos.items():
            ctx.con.execute("DELETE FROM mtto_ppto WHERE empresa=? AND escenario=?", (empresa, esc))
            insertar_por_lotes(ctx, "mtto_ppto(empresa, escenario, placa, numero_interno, tipo, concepto, orden, "
                                     "valor, es_global, texto_original)",
                                [(empresa, esc, r.placa, r.numero_interno, r.tipo, r.concepto, int(r.orden),
                                  float(r.valor), int(r.es_global), r.texto_original) for r in largo.itertuples(index=False)],
                                lote=80)
            ctx.registrar_carga(ctx.usuario, "Presupuesto flota", g.name,
                                f"{empresa} {esc}: {len(largo)} filas, {E.pesos(largo['valor'].sum())}")
        ctx.con.commit()
        st.success(f"Presupuesto de {empresa} guardado: " + ", ".join(listos))
        st.rerun()


def _admin_historico(ctx, empresa):
    exigir_admin(ctx)
    st.divider()
    st.markdown(f"**3. Histórico de clasificación (opcional) · {empresa}**  \nExcel con columnas TEXTO, PROVEEDOR (opcional) y "
                "CONCEPTO, con movimientos de años anteriores ya clasificados. El concepto debe llamarse igual que en el presupuesto. "
                "El sistema aprende de él (para las dos compañías): reemplaza el histórico que cargaste antes para "
                f"{empresa}, pero no toca tus reasignaciones manuales.")
    h = st.file_uploader("Histórico de clasificación (.xlsx)", type=["xlsx"], key=f"mt_up_hist_{empresa}")
    if not (h and st.button(f"Cargar histórico · {empresa}", key=f"mt_cargar_hist_{empresa}")):
        return
    df = pd.read_excel(h, dtype=str)
    c_t, c_p, c_c = _columna(df, "TEXTO"), _columna(df, "PROVEEDOR", "TERCERO"), _columna(df, "CONCEPTO")
    if not (c_t and c_c):
        st.error("Necesito las columnas TEXTO y CONCEPTO.")
        return
    cat = ctx.leer("SELECT DISTINCT concepto FROM mtto_ppto")["concepto"].tolist() + L.CONCEPTOS_TS
    por_nombre = {L.norm_texto(c): c for c in cat}
    oficial = ctx.leer("SELECT placa FROM mtto_placas")["placa"].tolist()
    d = pd.DataFrame({"texto": df[c_t], "tercero": df[c_p] if c_p else "", "concepto_h": df[c_c].map(L.norm_texto)})
    d = L.asignar_placas(d, oficial)
    d["concepto"] = d["concepto_h"].map(por_nombre)
    d["texto_tipo"] = [L.firma_texto(t, p) for t, p in zip(d["texto"], d["placa"])]
    malos = d[d["concepto"].isna()]
    d = d[d["concepto"].notna() & (d["texto_tipo"] != "")]
    ctx.con.execute("DELETE FROM mtto_clasif_manual WHERE empresa=? AND origen='Archivo histórico'", (empresa,))
    ahora_txt = ahora().strftime("%Y-%m-%d %H:%M")
    if len(d):
        insertar_por_lotes(ctx, "mtto_clasif_manual(empresa, llave, concepto, texto_tipo, tercero, origen, usuario, fecha)",
                            [(empresa, "", r.concepto, r.texto_tipo, L.norm_texto(r.tercero), "Archivo histórico",
                              ctx.usuario, ahora_txt) for r in d.itertuples()])
    ctx.con.commit()
    ctx.registrar_carga(ctx.usuario, "Histórico clasificación", h.name, f"{empresa}: {len(d)} filas usadas de {len(df)}")
    st.success(f"{len(d)} filas del histórico cargadas.")
    if len(malos):
        st.warning(f"{len(malos)} filas con un concepto que no existe en el presupuesto no se cargaron: "
                   + ", ".join(sorted(set(malos['concepto_h']))[:15]))


def _admin_ts(ctx, empresa, oficial):
    exigir_admin(ctx)
    st.divider()
    st.markdown(f"**4. Presupuesto de Tecnomecánica y SOAT · {empresa}**  \nExcel con una hoja por concepto (placa en filas, meses en "
                "columnas, fila «TOTAL MES»). Cada archivo se guarda en el presupuesto que elijas (Inicial, 4+8 u 8+4 para 2026; los meses de 2027 "
                "son el Inicial 2027) y se valida cada mes contra «TOTAL MES». Ojo: la columna TOTAL del archivo suma solo 2027. Reemplaza lo cargado "
                f"de esos conceptos y años en ese presupuesto para {empresa}.")
    t = st.file_uploader("Tecnomecánica y SOAT (.xlsx)", type=["xlsx"], key=f"mt_up_ts_{empresa}")
    if not t:
        return
    xt = pd.ExcelFile(t)
    version = st.selectbox("Presupuesto al que corresponde el archivo", list(P.VERSIONES), index=list(P.VERSIONES).index(version_elegida()),
                           key=f"mt_ts_ver_{empresa}", format_func=P.etiqueta, help=P.AYUDA)
    elegidas = {}
    for concepto in L.CONCEPTOS_TS:
        opciones = ["(no cargar)"] + xt.sheet_names
        clave = L.norm_texto(concepto)[:4]                                  # TECN / SOAT
        sugerida = next((h for h in xt.sheet_names if clave in L.norm_texto(h)), None)
        hoja = st.selectbox(f"Hoja de {concepto}", opciones, key=f"mt_ts_hoja_{concepto}_{empresa}",
                            index=opciones.index(sugerida) if sugerida else 0)
        if hoja != "(no cargar)":
            elegidas[concepto] = (hoja, xt.parse(hoja))
    if not elegidas:
        return
    try:
        largo, info = L.leer_ts(elegidas)
    except ValueError as e:
        st.error(str(e))
        return
    ok = True
    for concepto, i in info["hojas"].items():
        bien = not i["meses_que_no_cuadran"] and not i["filas_que_no_cuadran"] and i["tiene_total_mes"]
        ok &= bien
        por_anio = " · ".join(f"{a}: {E.pesos(v)}" for a, v in sorted(i["por_anio"].items()))
        (st.success if bien else st.error)(
            f"**{concepto}** (hoja {i['hoja']}): {i['n_placas']} placas · {por_anio}."
            + ("" if bien else f" Meses que no cuadran con «TOTAL MES»: {', '.join(i['meses_que_no_cuadran']) or '—'}; "
                               f"filas cuyo TOTAL no cuadra: {i['filas_que_no_cuadran']}."))
    if info["duplicadas"]:
        st.warning("Placas repetidas en el archivo: " + ", ".join(sorted(set(info["duplicadas"]))))
    fuera = [p for p in info["placas"] if p not in oficial]
    if fuera:
        st.warning("Placas que no están en el listado oficial (se cargan igual, pero sus movimientos no se podrán identificar "
                   "solos): " + ", ".join(fuera))
    if ok and st.button(f"Guardar Tecnomecánica y SOAT · {empresa}", key=f"mt_guardar_ts_{empresa}", icon=":material/save:"):
        conceptos = list(info["hojas"])
        for anio in sorted(largo["anio"].unique()):
            cond, par = P.condicion_version(P.version_fila(anio, version))
            ctx.con.execute("DELETE FROM mtto_ppto_ts WHERE empresa=? AND anio=? AND concepto IN (" + ",".join("?" * len(conceptos)) + f") AND {cond}",
                            (empresa, int(anio), *conceptos, *par))
        insertar_por_lotes(ctx, "mtto_ppto_ts(empresa, placa, concepto, anio, mes, valor, texto_original, version)",
                            [(empresa, r.placa, r.concepto, int(r.anio), int(r.mes), float(r.valor), r.texto_original, P.version_fila(r.anio, version))
                             for r in largo.itertuples(index=False)])
        ctx.con.commit()
        ctx.registrar_carga(ctx.usuario, "Presupuesto Tecnomecánica/SOAT", t.name,
                            f"{empresa} {P.etiqueta(version)}: {len(largo)} filas, {E.pesos(largo['valor'].sum())}")
        st.success(f"Presupuesto {version} de Tecnomecánica y SOAT de {empresa} guardado.")
        st.rerun()


# ================================================================== diagnóstico de nombres de sub-rubro
def _diagnostico(ppto: pd.DataFrame, ejec: pd.DataFrame):
    """Muestra qué sub-rubros parecidos a los del módulo existen en la base (detecta diferencias de nombre) y de dónde
    salen los movimientos de SOAT y tecnomecánica (por su texto). Separado por compañía."""
    patron = "flota|transport|soat|segur|tecno"
    claves = ["empresa", "codigo", "sub_rubro"]
    p = ppto[ppto["_sub"].str.contains(patron)].groupby(claves)["valor"].agg(presupuesto="sum", filas_presupuesto="size")
    e = ejec[ejec["_sub"].str.contains(patron)].groupby(claves)["valor"].agg(ejecutado="sum", movimientos="size")
    t = p.join(e, how="outer").reset_index()
    if t.empty:
        st.warning("No hay ningún sub-rubro con «flota», «transporte», «soat», «seguro» o «tecno» en el presupuesto ni "
                   "en la ejecución de este año.")
    else:
        st.dataframe(t, hide_index=True, width="stretch", column_config={"empresa": "Compañía"})
    cand = ejec[L.candidatos_ts(ejec)]
    st.markdown("**Movimientos cuyo texto o cuenta habla de SOAT o tecnomecánica, por sub-rubro**")
    if cand.empty:
        st.caption("Ninguno en el año seleccionado.")
    else:
        st.dataframe(cand.groupby(claves)["valor"].agg(movimientos="size", valor="sum").reset_index(),
                     hide_index=True, width="stretch", column_config={"empresa": "Compañía"})
    st.caption(f"El módulo busca el sub-rubro «{L.SUBRUBRO_FLOTA}» (SUBRUBRO_FLOTA en logica_m.py) y trae además los movimientos "
               "de SOAT/tecnomecánica de cualquier otro sub-rubro. Si en la base el nombre es otro, corrígelo ahí.")


def _soporte(S, empresa: str, mes: int, detalle_meses: bool = False) -> bytes:
    """Excel «Archivo de ejecución de mantenimiento» de UNA compañía, con «Resumen» (presupuesto de todos los meses y ejecución
    mes a mes hasta el mes elegido, por sub-rubro; acumulado aunque se consulte un solo mes) y una hoja de movimientos por sub-rubro (los del mes consultado). Lo puede
    descargar cualquier usuario (quien no ve todo recibe solo lo de su gerencia). Respeta los movimientos eliminados; no depende
    del filtro de placa (es el soporte del rubro completo)."""
    ctx, cfg = S.ctx, S.cfg                                  # lo puede descargar cualquier usuario; _rubro respeta su gerencia
    ppto, ejec = _rubro(S, empresa, detalle_flota=True)
    ejec = ejec.copy()
    ejec_resumen = ejec[["sub_rubro", "mes", "valor"]].assign(mes=pd.to_numeric(ejec["mes"], errors="coerce")) if len(ejec) else None       # «Resumen»: acumulado desde el inicio del escenario
    if len(ejec):
        ejec = ejec[pd.to_numeric(ejec["mes"], errors="coerce") >= L.desde_mes(cfg)]      # hojas de movimientos: solo el mes consultado
    if len(ejec):
        crudo = ctx.leer("SELECT id, raw FROM ejecucion WHERE anio=? AND empresa=?", (int(cfg["anio"]), empresa))
        ejec = ejec.merge(crudo, on="id", how="left") if "id" in ejec else ejec.assign(raw="")
        num_cuenta = L.numeros_cuenta(crudo)                 # el detalle de SISPO usa el número de cuenta de SAP que reemplaza
    else:
        ejec = ejec.assign(raw="")
        num_cuenta = {}
    return L.exportar_soporte(ppto, ejec, dict(cfg, escenario=S.escenario), mes, P.rotulo(S.escenario),
                              detalle_meses=detalle_meses, num_cuenta=num_cuenta, sin_hoja=L.SUBRUBROS_SIN_HOJA_SOPORTE,
                              ejec_resumen=ejec_resumen)


def _excel_control(S, ts_mes: pd.DataFrame) -> bytes:
    """Excel de control de 3 hojas (trae el detalle de movimientos): solo administrador, también en la lógica."""
    exigir_admin(S.ctx)
    return L.exportar_excel({e: S.vistas_emp[e] for e in S.sel}, ts_mes, S.cfg)


def _estado_cargas(S) -> pd.DataFrame:
    """Qué hay cargado de cada compañía: sirve para ver que ALDC y ALSM se cargaron cada una por su lado."""
    filas = []
    for e, d in S.datos_e.items():
        mv = S.mov_pre[S.mov_pre["empresa"] == e]
        filas.append({"Compañía": e, "Movimientos en el periodo": len(mv), "Valor movimientos": float(mv["valor"].sum()),
                      f"Filas ppto flota ({S.escenario})": int((d.ppto["es_global"] != 2).sum()) if len(d.ppto) else 0,
                      "Placas con ppto Tecnomecánica/SOAT": int(d.ts_per["placa"].nunique()) if len(d.ts_per) else 0,
                      "Movimientos excluidos": int((S.mov_excl["empresa"] == e).sum())})
    return pd.DataFrame(filas)


# ================================================================== pantalla principal
def _mostrar(ctx, tecnico: bool = False):
    leer, usuario, es_admin = ctx.leer, ctx.usuario, ctx.es_admin
    st.session_state["_mt_tecnico"] = bool(tecnico and es_admin)
    ver_todo = getattr(ctx, "ver_todo", es_admin)
    _asegurar_tablas(ctx)
    zona_encabezado = st.container()

    # Barra de control propia de Mantenimiento (reemplaza a «Filtros del informe», que aquí no aplican: el año y la
    # versión los define el escenario). El filtro de placa es GLOBAL: está arriba de las pestañas y cambia los datos.
    with st.container(key="mt_barra"):
        if es_admin:
            c_emp, c_esc, c_hasta, c_placa = st.columns([0.9, 1.0, 0.9, 1.5], vertical_alignment="bottom")
        else:                                           # el usuario normal ve el consolidado: sin filtro por placa
            c_emp, c_esc, c_hasta = st.columns([1, 1, 1], vertical_alignment="bottom")
            c_placa = None
        vista_emp = c_emp.selectbox("Compañía", [TODAS, *EMPRESAS], key="mt_empresa",
                                    help="Consolidado = ALDC + ALSM. " + " · ".join(f"{e}: {EMPRESAS[e]}" for e in EMPRESAS))
        escenario = selector_escenario(c_esc, "mt_escenario", "Presupuesto",
                                       help=P.AYUDA + " Inicial 2027: presupuesto del año siguiente. Sus cifras nunca se mezclan.")
    cfg = dict(L.ESCENARIOS[escenario], escenario=escenario)
    sel = list(EMPRESAS) if vista_emp == TODAS else [vista_emp]
    multi = len(sel) > 1

    # ------------------------------------------------------------------ datos de cada compañía
    asig = asignacion.mapa(leer)
    datos_e = {e: _datos_empresa(ctx, e, cfg, asig) for e in EMPRESAS}
    aviso_ppto = P.aviso_base(leer, cfg, sel)
    if aviso_ppto:
        st.caption(aviso_ppto)
    oficial = leer("SELECT placa, numero_interno, tipo FROM mtto_placas")
    if not ver_todo:                                    # solo ve la flota quien la tiene asignada
        tiene = False
        for d in datos_e.values():
            d.pool = d.pool[d.pool["gerencia"] == usuario]
            subs = d.ppto_base[d.ppto_base["sub_rubro"].fillna("").map(cargas.norm) == cargas.norm(L.SUBRUBRO_FLOTA)]
            tiene |= d.pool.shape[0] > 0 or (not subs.empty and (asignacion.columna(subs, asig) == usuario).any())
        if not tiene:
            st.info("Tu gerencia no tiene asignado el sub-rubro «Flota y Equipo de transporte».")
            return
    m0, m1 = cfg["meses"]
    pool_todo = pd.concat([d.pool for d in datos_e.values()], ignore_index=True)
    en_ventana = pool_todo[(pool_todo["mes"] >= m0) & (pool_todo["mes"] <= m1)]
    ult = int(en_ventana["mes"].max()) if not en_ventana.empty else m1
    sel_mes = c_hasta.selectbox("Período", [0, *range(m0, m1 + 1)], key=f"mt_mes_{escenario}",
                                format_func=lambda m: f"Acumulado a {MESES_L[ult - 1]}" if m == 0 else MESES_L[m - 1].capitalize(),
                                help="Un mes muestra y descarga SOLO ese mes (sin acumular): su presupuesto y su ejecución. El presupuesto por placa y concepto se carga para todo el escenario, así que se lleva al mes con el peso de ese mes en el presupuesto mensual de Flota. «Acumulado» suma desde el inicio del escenario hasta el último mes con ejecución, con el presupuesto total.")
    hasta_mes = sel_mes or ult
    if sel_mes:                                         # un solo mes: todo el cálculo (movimientos, presupuesto, tablas, gráficos, Excel) usa ese mes
        cfg = dict(cfg, desde=sel_mes)
    if sel_mes:
        hasta = f"{MESES_L[sel_mes - 1]} {cfg['anio']}"
    elif m0 == hasta_mes:
        hasta = f"{MESES_L[hasta_mes - 1]} {cfg['anio']}"
    else:
        hasta = f"{MESES_L[m0 - 1]}–{MESES_L[hasta_mes - 1]} {cfg['anio']}" if m0 != 1 else f"a {MESES_L[hasta_mes - 1]} {cfg['anio']}"

    ppto_anual = {e: d.ppto_all for e, d in datos_e.items()}              # presupuesto total (estructura y respaldo)
    ppto_todo = pd.concat(list(ppto_anual.values()), ignore_index=True)
    ppto_emp, sin_mensual = ppto_anual, []
    if sel_mes:                                          # un mes: el presupuesto también es el de ese mes
        ppto_emp = {}
        for e, d in datos_e.items():
            ppto_emp[e], f_ = _ppto_del_mes(d, cfg, sel_mes, asig, None if ver_todo else usuario)
            if f_ is None and e in sel and len(d.ppto):
                sin_mensual.append(e)
    if not (ppto_todo["es_global"] != 2).any():
        zona_encabezado.html(E.encabezado(
            "Mantenimiento" + ("" if ver_todo else f" · {usuario}"),
            _subtitulo(sel), [(vista_emp, "filtro")]))
        st.warning(f"No hay presupuesto de flota cargado para **{escenario}** en ninguna compañía. El administrador lo carga en "
                   "Administración, pestaña «Mantenimiento y Operaciones».", icon=":material/warning:")
        return
    if oficial.empty:
        st.warning("No hay listado oficial de placas: todos los movimientos aparecen como «SIN PLACA IDENTIFICADA». "
                   "El administrador lo carga en Administración, pestaña «Mantenimiento y Operaciones».", icon=":material/warning:")

    # selector GLOBAL de placa: filtra los datos de Placas y Tecnomecánica/SOAT (los generales no se atribuyen a placas)
    ts_placas = {p for d in datos_e.values() for p in d.ts_per["placa"]}
    placas_edit = sorted((set(ppto_todo.loc[ppto_todo["es_global"] == 0, "placa"]) | ts_placas | set(oficial["placa"])) - {""})
    placas_op = [TODAS_PLACAS, *placas_edit, L.SIN_PLACA]
    if st.session_state.get("mt_f_placa") not in placas_op:
        st.session_state["mt_f_placa"] = TODAS_PLACAS
    if es_admin:
        placa_f = c_placa.selectbox("Placa", placas_op, key="mt_f_placa",
                                    help="Filtro global: cambia las cifras de Flota y Tecnomecánica/SOAT (tablas, gráficos, detalle y Excel). "
                                         "Los conceptos generales no se atribuyen a una placa.")
        placa = None if placa_f == TODAS_PLACAS else placa_f
    else:
        placa = None
    zona_encabezado.html(E.encabezado(
        "Mantenimiento" + ("" if ver_todo else f" · {usuario}"),
        _subtitulo(sel),
        [(vista_emp if not multi else f"Consolidado · {' + '.join(sel)}", "filtro")] + ([(f"Placa {placa}", "filtro")] if placa else [])))
    if placa:
        st.html(f'<div class="mt-filtro" style="display:inline-block;margin:.2rem 0 .6rem;padding:.35rem .8rem;border-radius:8px;'
                f'background:#eaf1fb;color:#1f3a5f;font-size:.82rem"><b>Filtro activo: placa {escape(placa)}.</b> Presupuesto, ejecución, saldo, % y detalle de '
                "Flota y Tecnomecánica/SOAT son solo de esta placa. Los conceptos generales no se atribuyen a placas: no se muestran "
                f"y no entran al total de la placa. Para volver al consolidado elige «{TODAS_PLACAS}».</div>")

    # ------------------------------------------------------------------ clasificación y cálculo (una sola base de movimientos)
    catalogo = L.catalogo_conceptos(ppto_todo)
    tipos = L.tipos_concepto(ppto_todo)
    reglas_db = leer("SELECT orden, patron, proveedor, concepto, confianza, observacion, activa FROM mtto_reglas ORDER BY orden")
    reglas = L.asegurar_regla_lavado(
        L.asegurar_reglas_ts(reglas_db if not reglas_db.empty else L.reglas_iniciales(catalogo), catalogo), catalogo)
    manual = _normalizar_llaves(leer("SELECT empresa, llave, concepto, texto_tipo, tercero, origen, placa FROM mtto_clasif_manual"))
    excluidos = _normalizar_llaves(leer("SELECT empresa, llave, fecha_mov, documento, tercero, texto, valor, concepto, placa, motivo, "
                                        "usuario, fecha FROM mtto_excluidos"))
    # SISPO: líneas ya aplicadas del año del escenario y movimientos genéricos de SAP que reemplazan
    pool_sap = _pool_sap(datos_e)
    lin_sispo = leer("SELECT * FROM mtto_sispo_lineas WHERE periodo >= ? AND periodo <= ?", (int(cfg["anio"]) * 100 + 1, int(cfg["anio"]) * 100 + 12))
    rep_sispo = leer("SELECT empresa, periodo, cuenta, llave, gerencia, cc, codigo, sub_rubro, sub_rubro_sap, valor "
                     "FROM mtto_sispo_reemplazados WHERE periodo >= ? AND periodo <= ?",
                     (int(cfg["anio"]) * 100 + 1, int(cfg["anio"]) * 100 + 12))
    # registros que dejó la prueba de octubre (aplicados sin conciliar con SAP): no entran a ningún cálculo hasta revertirlos y reaplicarlos
    her = leer("SELECT empresa, periodo, cuenta FROM mtto_sispo_periodo WHERE estado=?", (ESTADO_APLICACION_SIN_SAP_HEREDADA,))
    if len(her) and len(lin_sispo):
        k_her = {(r.empresa, int(r.periodo), L.cuenta_de(r.cuenta) or L.SISPO_CUENTA) for r in her.itertuples()}
        k_lin = [(e, int(p_), L.cuenta_de(c) or L.SISPO_CUENTA) for e, p_, c in zip(lin_sispo["empresa"], lin_sispo["periodo"], lin_sispo["cuenta_nombre"])]
        lin_sispo = lin_sispo[[k not in k_her for k in k_lin]]
        if len(rep_sispo):
            k_rep = [(e, int(p_), L.cuenta_de(c) or L.SISPO_CUENTA) for e, p_, c in zip(rep_sispo["empresa"], rep_sispo["periodo"], rep_sispo["cuenta"])]
            rep_sispo = rep_sispo[[k not in k_her for k in k_rep]]
    # la página Flota solo lleva lo de la cuenta de la flota; las demás cuentas se ven en el rubro (Mantenimiento, Contenedores, soporte)
    sispo_flota = L.sispo_de_cuentas(lin_sispo, rep_sispo, [L.SISPO_CUENTA])
    sispo_otras = L.sispo_de_cuentas(lin_sispo, rep_sispo, [c for c in L.SISPO_CUENTAS if c != L.SISPO_CUENTA])
    sap_salidas = _pool_salidas(datos_e, asig) if es_admin else pd.DataFrame()
    mov_pre, mov_todos, mov_excl = _movimientos_maestro(datos_e, cfg, hasta_mes, oficial, reglas, manual, catalogo, tipos, excluidos,
                                                        pool_sap=pool_sap, sispo=sispo_flota,
                                                        solo_gerencia=None if ver_todo else usuario)

    vistas_emp = {e: L.calcular(ppto_emp[e], mov_todos[mov_todos["empresa"] == e], oficial, placa, tipos) for e in EMPRESAS}
    vistas = vistas_emp[sel[0]] if not multi else L.calcular(
        pd.concat([ppto_emp[e] for e in sel], ignore_index=True), mov_todos[mov_todos["empresa"].isin(sel)], oficial, placa, tipos)
    ppto_sel = pd.concat([ppto_emp[e] for e in sel], ignore_index=True)
    ppto_sel_anual = pd.concat([ppto_anual[e] for e in sel], ignore_index=True)
    ppto_val = ppto_sel[(ppto_sel["es_global"] == 1) | (ppto_sel["placa"] == placa)] if placa else ppto_sel

    def alcance(df):                                    # mismo recorte que hace calcular(): compañías elegidas y placa
        d = df[df["empresa"].isin(sel)]
        return d[(d["ambito"] == L.AMB_GEN) | (d["placa"] == placa)] if placa else d

    n1, n2, conflictos = L.construir_memoria(manual, catalogo)
    man = manual[(manual["origen"] == "Manual") & manual["llave"].fillna("").ne("")]
    mv_v = vistas["movimientos"]
    valid = None
    if es_admin:                                        # las validaciones muestran detalle interno: solo administrador
        valid = L.validaciones(vistas, oficial, ppto_val, dict(
            manuales=int((mv_v["origen"] == "Manual").sum()), placas_manuales=int((mv_v["placa_estado"] == "Asignada a mano").sum()),
            firmas=len(n1) + len(n2), conflictos=conflictos, llaves_repetidas=int(man["llave"].duplicated().sum()),
            huerfanas=int((~man["llave"].isin(set(mov_pre["llave"]))).sum()),
            fuente_total=float(alcance(mov_pre)["valor"].sum()), excluidos_valor=float(alcance(mov_excl)["valor"].sum()),
            excluidos_n=len(alcance(mov_excl))))
        if multi:                                       # el consolidado debe ser exactamente la suma de las compañías
            tot = lambda v_: v_["resumen"].iloc[-1]
            dp = float(tot(vistas)["presupuesto"] - sum(tot(vistas_emp[e])["presupuesto"] for e in sel))
            de = float(tot(vistas)["ejecutado"] - sum(tot(vistas_emp[e])["ejecutado"] for e in sel))
            valid.loc[len(valid)] = ["Consolidado = suma de las compañías", "✔ Correcto" if abs(dp) < 1 and abs(de) < 1 else "⚠ Revisar",
                                     f"Diferencia en presupuesto: {E.pesos(dp)}; en ejecución: {E.pesos(de)}. El Excel se arma por compañía."]

    if es_admin and valid is not None:
        rs_ts, _ = _conciliacion_ts(SimpleNamespace(sap_pool=pool_sap, sel=sel, mov_todos=mov_todos, mov_excl=mov_excl, sispo_flota=sispo_flota,
                                                    cfg=cfg, hasta_mes=hasta_mes))
        mala = rs_ts[(rs_ts["diferencia"].abs() >= 0.5) | (rs_ts["sin_explicar"].abs() >= 0.5) | (rs_ts["duplicados"] > 0)] if len(rs_ts) else rs_ts
        valid.loc[len(valid)] = ["Tecnomecánica y SOAT = SAP (BASE GASTOS EXPLOTACIO)", "✔ Correcto" if mala.empty else "⚠ Revisar",
                                 "SOAT y Tecnomecánica de la ejecución suman lo mismo que SAP, sin duplicados." if mala.empty else
                                 "Diferencia vs SAP: " + "; ".join(f"{r.empresa} {r.concepto} {E.pesos(r.diferencia)}" for r in mala.itertuples())
                                 + ". El detalle está en Administración → Revisión técnica → Conciliación de Tecnomecánica y SOAT."]

    ts_mes_sel = pd.concat([datos_e[e].ts_mes for e in sel], ignore_index=True)
    ts_scen = ts_mes_sel[(ts_mes_sel["anio"] == cfg["anio"]) & (ts_mes_sel["mes"] >= m0) & (ts_mes_sel["mes"] <= m1)]
    ts_per_sel = pd.concat([datos_e[e].ts_per for e in sel], ignore_index=True)
    ppto_mes = {k: sorted(g.groupby("mes")["valor"].sum().items()) for k, g in ts_scen.groupby(["placa", "concepto"])} if len(ts_scen) else {}

    tipo_ppto = {}                                      # placa -> concepto presupuestal (columna TIPO VEHICULO del archivo)
    for r in ppto_sel[ppto_sel["es_global"] == 0].itertuples():
        if r.placa and str(r.tipo or "").strip():
            tipo_ppto.setdefault(r.placa, " ".join(str(r.tipo).split()))
    S = SimpleNamespace(
        ctx=ctx, asig=asig, sap_pool=pool_sap, sap_salidas=sap_salidas, oficial=oficial, tipos=tipos, ppto_sel=ppto_sel, ppto_sel_anual=ppto_sel_anual, lin_sispo=sispo_flota[0], sispo_flota=sispo_flota, sispo_otras=sispo_otras, registro_placas=oficial[["placa", "numero_interno"]], ver_todo=ver_todo, sel=sel, multi=multi, escenario=escenario, cfg=cfg, m0=m0, m1=m1, hasta=hasta, hasta_mes=hasta_mes,
        placa=placa, vistas=vistas, vistas_emp=vistas_emp, catalogo=catalogo, placas_edit=placas_edit, manual=manual,
        es_admin=es_admin, ts_scen=ts_scen, ppto_mes=ppto_mes, datos_e=datos_e, mov_pre=mov_pre, mov_todos=mov_todos,
        mov_excl=mov_excl, excluidos=excluidos, rubro_cache={}, contenedores_omitidos={}, tipo_ppto=tipo_ppto, ult=ult,
        emp_placa=_empresas_por_placa(ppto_sel, mov_todos[mov_todos["empresa"].isin(sel)]),
        ts_original=ts_per_sel.drop_duplicates("concepto").set_index("concepto")["texto_original"] if len(ts_per_sel) else {},
        manual_prev={r.llave: (r.concepto or "", r.placa or "") for r in man.itertuples()}, sel_mes=sel_mes)

    # ------------------------------------------------------------------ validación cruzada del rubro (administrador)
    if es_admin and not placa:
        pr, er = _rubro_sel(S)
        tr = L.tabla_subrubros(pr, er, cfg, hasta_mes)
        fl = tr[tr["sub_rubro"].map(L.norm_texto) == L.norm_texto(L.SUBRUBRO_FLOTA)]
        mod = vistas["resumen"].iloc[-1]
        dp_ = float(fl["presupuesto"].sum() - mod["presupuesto"])
        de_ = float(fl["ejecutado"].sum() - mod["ejecutado"])
        valid.loc[len(valid)] = ["Flota del rubro = Flota del módulo (Placas + Generales + Tecnomecánica/SOAT)",
                                 "✔ Correcto" if abs(dp_) < 1 and abs(de_) < 1 else "⚠ Revisar",
                                 f"Diferencia en presupuesto: {E.pesos(dp_)}; en ejecución: {E.pesos(de_)}. La pestaña Mantenimiento lee el rubro "
                                 "cargado en Presupuesto; Flota lee el detalle por placa cargado en Administración."]

    # ------------------------------------------------------------------ descargas y validaciones (solo administrador)
    if es_admin and _tecnico():
        with st.expander("Descargas y validaciones (administrador)", icon=":material/download:", expanded=True):
            nombre = f"mantenimiento_{escenario.replace(' ', '_')}_{'consolidado' if multi else sel[0]}" + (f"_{placa}" if placa else "") + ".xlsx"
            st.download_button("Descargar Excel de control", lambda: _excel_control(S, ts_mes_sel), nombre,
                               icon=":material/download:", key="mt_excel",
                               help="Tres hojas: VEHÍCULOS (Placas + Generales), TECNOMECÁNICAS y SOAT, con el detalle de movimientos. "
                                    "Respeta la compañía y la placa elegidas; sin filtros, el consolidado completo.")
            st.markdown("**Validaciones de los datos**")
            st.dataframe(valid, hide_index=True, width="stretch")
            st.markdown("**Qué hay cargado de cada compañía**")
            st.dataframe(_estado_cargas(S), hide_index=True, width="stretch", column_config={
                "Valor movimientos": st.column_config.NumberColumn(format="accounting")})
            sin_mov = [e for e in EMPRESAS if S.mov_pre[S.mov_pre["empresa"] == e].empty]
            if sin_mov:
                st.warning("No hay movimientos de " + ", ".join(sin_mov) + f" en {escenario} ({hasta}). Se muestran sus presupuestos, "
                           "pero la ejecución sale en cero hasta que se cargue en el módulo de ejecución.", icon=":material/warning:")
            st.caption("El Excel se genera con las mismas tablas de la pantalla, por eso sus totales coinciden.")

    if sin_mensual:
        st.warning(f"{', '.join(sin_mensual)}: no hay presupuesto mensual de Flota cargado, así que el presupuesto por placa y concepto no se "
                   f"puede llevar a {MESES_L[sel_mes - 1]}: se muestra el presupuesto total.", icon=":material/warning:")
    # ------------------------------------------------------------------ pestañas
    con_cont = any(e not in L.EMPRESAS_SIN_CONTENEDORES for e in sel)       # SM no tiene Contenedores: sin pestaña si solo se ve SM
    nombres_tabs = ["Resumen", "Flota y Equipo de Transporte", "Tecnomecánica y SOAT"] + (["Contenedores"] if con_cont else [])
    if not _tecnico():
        tabs_ = st.tabs(nombres_tabs)
        with tabs_[0]:
            _tab_mantenimiento(S)
        with tabs_[1]:
            _tab_flota(S)
        with tabs_[2]:
            _tab_ts(S)
        if con_cont:
            with tabs_[3]:
                _tab_contenedores(S)
    else:
        with st.expander("Descargas de ejecución · Archivo de ejecución e informe de placas", icon=":material/download:", expanded=True):
            _descarga_soporte(S)
            st.caption("El informe de placas (ejecución vs presupuesto por mes, por placa y con las 5 referencias de mayor participación) "
                       "está en «Detalle de Flota», más abajo.")
        for e_, (np_, ne_, ve_) in S.contenedores_omitidos.items():
            if np_ or ne_:
                st.warning(f"{e_}: la compañía no tiene Contenedores; se dejaron fuera {np_} filas de presupuesto y {ne_} movimientos "
                           f"({E.pesos(ve_)}) que venían marcados como Contenedores.", icon=":material/rule:")
        with st.expander("Conciliación de Tecnomecánica y SOAT contra SAP", icon=":material/balance:"):
            _mostrar_conciliacion_ts(S)
        with st.expander("Control de Staf Mantenimiento y genéricos de SAP sin reemplazar", icon=":material/rule:"):
            _control_staf(S)
            for e_ in S.sel:
                pend_ = _genericos_sin_reemplazar(S, e_, S.hasta_mes)
                if len(pend_):
                    st.warning(f"{e_}: {len(pend_)} grupos de «Salida de inventario» de SAP sin reemplazar por SISPO.", icon=":material/rule:")
                    st.dataframe(pend_, hide_index=True, width="stretch", column_config={
                        "Movimientos SAP": st.column_config.NumberColumn(format="%d"), "Valor SAP": st.column_config.NumberColumn(format="accounting")})
        with st.expander("Flota por ámbito (Placas · Generales · Tecnomecánica y SOAT)", icon=":material/table:"):
            _tabla_barras(S.vistas["resumen"], "Ámbito", "ambito", 190)
        with st.expander("Informe de placas y descargas de Flota", icon=":material/directions_car:", expanded=True):
            _tab_flota(S)

    # lo que sigue es técnico y solo del administrador: vive en Administración (la lógica de cada función lo vuelve a exigir)
    if es_admin and _tecnico():
        with st.expander("¿Qué sub-rubros hay en la base?", icon=":material/search:"):
            _diagnostico(pd.concat([d.ppto_base for d in datos_e.values()], ignore_index=True),
                         pd.concat([d.ejec for d in datos_e.values()], ignore_index=True))


def _verificar_logica() -> bool:
    """`logica_m` es otro archivo: si la app tiene en memoria una copia vieja, incompleta o un módulo vacío con ese nombre, le
    faltan nombres que este módulo usa. Primero se intenta recargarlo; si no se puede (p. ej. no encuentra el archivo en el path), se
    carga directamente desde el archivo que está junto a este módulo. Si aun así faltan nombres, se muestra qué se cargó."""
    import importlib
    import importlib.util
    import os
    import sys
    global L
    requeridos = ("ESCENARIOS", "es_staf_otros", "ids_staf_otros_raw", "ids_staf_otros_ejec", "asegurar_regla_lavado", "exportar_soporte", "numeros_cuenta")
    faltan = lambda m: [n for n in requeridos if not hasattr(m, n)]
    if not faltan(L):
        return True
    previo = f"{type(L).__name__} · archivo={getattr(L, '__file__', None)} · spec={getattr(L, '__spec__', None)} · nombres={len(vars(L))}"
    try:
        importlib.reload(L)
    except Exception:
        pass
    if not faltan(L):
        return True
    ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logica_m.py")
    try:
        spec = importlib.util.spec_from_file_location("logica_m", ruta)
        nuevo = importlib.util.module_from_spec(spec)
        sys.modules["logica_m"] = nuevo
        spec.loader.exec_module(nuevo)
        if not faltan(nuevo):
            L = nuevo
            return True
        detalle = f"Se cargó {ruta} pero le faltan: {faltan(nuevo)}"
    except Exception:
        detalle = "Al cargar " + ruta + " falló:\n" + traceback.format_exc()
    st.error("La app no está usando el logica_m.py actual (faltan: " + ", ".join(faltan(L)) + ").")
    st.code(f"Módulo que había en memoria: {previo}\nTamaño del archivo junto a este módulo: "
            f"{os.path.getsize(ruta) if os.path.exists(ruta) else 'no existe'} bytes (el actual pesa 133.025)\n{detalle}")
    return False


def admin_revision_tecnica(ctx):
    """Administración: lo técnico de Mantenimiento (validaciones, estado de cargas, SISPO aplicado y descargas
    de control). Usa los mismos cálculos que la página del módulo."""
    if not ctx.es_admin:
        return
    try:
        _mostrar(ctx, tecnico=True)
    except Exception:
        st.error("La revisión técnica de Mantenimiento tuvo un error. Copia este detalle y compártelo para corregirlo.")
        st.code(traceback.format_exc())
    finally:
        st.session_state["_mt_tecnico"] = False


def mostrar(ctx):
    """Punto de entrada. Si algo falla, muestra el error completo (Streamlit lo oculta en la nube)."""
    try:
        if not _verificar_logica():
            return
        _mostrar(ctx)
    except Exception:
        st.error("El módulo de Mantenimiento tuvo un error. Copia este detalle y compártelo para corregirlo.")
        st.code(traceback.format_exc())
