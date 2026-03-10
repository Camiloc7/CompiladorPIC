# -*- coding: utf-8 -*-
"""
COMPILADOR PIC - Python
Motor de limpieza, validación y alertas para bases PIC.
Optimizado: calamine, formato condicional, lru_cache, sets, to_dict.
"""
import os, sys, json, unicodedata, re
from datetime import datetime, date
from functools import lru_cache
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule

# ===================== CONSTANTES =====================
FILL_NARANJA = PatternFill(start_color="FFFFC000", end_color="FFFFC000", fill_type="solid")
FILL_ROJO    = PatternFill(start_color="FFFF9696", end_color="FFFF9696", fill_type="solid")
FILL_MORADO  = PatternFill(start_color="FFCC99FF", end_color="FFCC99FF", fill_type="solid")
FILL_VERDE   = PatternFill(start_color="FFE2EFDA", end_color="FFE2EFDA", fill_type="solid")
FILL_ROSA    = PatternFill(start_color="FFFFC8C8", end_color="FFFFC8C8", fill_type="solid")
FILL_AMARILLO= PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
FILL_ROJO_F  = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
HEADER_FILL = PatternFill(start_color="FF4472C4", end_color="FF4472C4", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")

GENERO_MAP = {
    "M": "MASCULINO", "MASCULINO": "MASCULINO", "HOMBRE": "MASCULINO", "MASC": "MASCULINO",
    "F": "FEMENINO",  "FEMENINO": "FEMENINO",   "MUJER": "FEMENINO",   "FEM": "FEMENINO",
    "N/A": "N/A", "NO APLICA": "N/A", "NAN": "", "NA": ""
}
FILAS_BASURA = {"", ".", "REGIMEN", "TOTAL", "NOMBRES Y APELLIDOS"}
NOMBRE_JSON_BASE = "diccionario_base.json"
NOMBRE_EXCEL_APRENDIDOS = "diccionario_aprendidos.xlsx"
KEYWORDS_FEMENINO = ["MUJER CABEZA", "GESTANTE", "LACTANTE", "MATERNA"]
CICLOS_VIDA = [
    ("0 A 5", 0, 5), ("6 A 11", 6, 11), ("12 A 17", 12, 17),
    ("18 A 28", 18, 28), ("29 A 59", 29, 59), ("60 A", 60, 120),
]
LEYENDA_COLORES = [
    ("FFFFC000", "Naranja",     "Sin género determinado — requiere revisión manual"),
    ("FFFF9696", "Rojo claro",  "Conflicto entre género del archivo y diccionario"),
    ("FFCC99FF", "Morado",      "Nombre posiblemente invertido (apellido primero)"),
    ("FFFFFF00", "Amarillo",    "Alerta leve: edad/ciclo vital/fecha inconsistente"),
    ("FFFF0000", "Rojo fuerte", "Alerta crítica: género vs condición especial"),
]
# Columna auxiliar de marcas (se agrega al final)
COL_MARCA = "__MARCA__"


# ===================== UTILIDADES (CON CACHE) =====================
@lru_cache(maxsize=32768)
def quitar_acentos(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in nfkd if not unicodedata.combining(c))

@lru_cache(maxsize=32768)
def limpiar_nombre_cached(texto: str) -> str:
    s = texto.strip().upper()
    s = quitar_acentos(s)
    return " ".join(s.split())

def limpiar_nombre(texto) -> str:
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    if str(texto).strip().upper() == "NAN": return ""
    return limpiar_nombre_cached(str(texto))

def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)

def limpiar_documento(val):
    if val is None or pd.isna(val) or val == "": return ""
    s = str(val).strip().upper()
    s = re.sub(r'[\s\.\,\-_]', '', s)
    if not s: return ""
    if s.isdigit():
        return int(s)
    return s

TIPO_DOC_MAP = {
    "CEDULA DE CIUDADANIA": "CC", "CEDULA DE EXTRANJERIA": "CE",
    "NUMERO UNICO DE IDENTIFICACION PERSONAL": "NUIP", "TARJETA DE IDENTIDAD": "TI",
    "PERMISO DE PROTECCION TEMPORAL": "PPT", "REGISTRO CIVIL": "RC",
    "NUMERO ESTABLECIDO POR LA SECRETARIA": "NES"
}

def limpiar_tipo_doc(val):
    if not val or pd.isna(val): return ""
    s = str(val).strip().upper()
    nfkd = unicodedata.normalize("NFKD", s)
    s_cl = "".join(c for c in nfkd if not unicodedata.combining(c)).strip()
    
    for abbr in ["CC", "CE", "NUIP", "TI", "PPT", "RC", "NES"]:
        if s_cl == abbr or s_cl.replace(".", "") == abbr:
            return abbr
        if s_cl.startswith(abbr + "-") or s_cl.startswith(abbr + " -"):
            return abbr
            
    for k, v in TIPO_DOC_MAP.items():
        if k in s_cl:
            return v
    return s_cl

def extraer_edad_num(val) -> int:
    if val is None: return -1
    try: return int(float(val))
    except: return -1

def extraer_anio_nacimiento(val) -> int:
    if val is None: return -1
    if isinstance(val, (datetime, date)):
        return val.year
    s = str(val).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try: return datetime.strptime(s[:10], fmt).year
        except: continue
    m = re.search(r'(19\d{2}|20\d{2})', s)
    if m: return int(m.group(1))
    return -1

@lru_cache(maxsize=256)
def formatear_fecha_ddmmaaaa(val_str: str) -> str:
    if not val_str: return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try: return datetime.strptime(val_str[:10], fmt).strftime("%d/%m/%Y")
        except: continue
    return val_str

def fmt_fecha(val) -> str:
    if val is None: return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%d/%m/%Y")
    return formatear_fecha_ddmmaaaa(str(val).strip())

def ciclo_esperado(edad: int) -> str:
    for label, lo, hi in CICLOS_VIDA:
        if lo <= edad <= hi: return label
    return ""

def separar_nombres_pegados(texto: str, vocab_set: set) -> str:
    if not vocab_set or " " in texto or len(texto) < 6: return texto
    n = len(texto)
    dp = [False] * (n + 1)
    dp[0] = True
    path = [-1] * (n + 1)
    
    for i in range(1, n + 1):
        for j in range(max(0, i - 15), i):
            if dp[j] and texto[j:i] in vocab_set:
                dp[i] = True
                path[i] = j
                break
                
    if dp[n]:
        res = []
        curr = n
        while curr > 0:
            prev = path[curr]
            res.append(texto[prev:curr])
            curr = prev
        return " ".join(res[::-1])
    return texto


# ===================== DICCIONARIO =====================
class DiccionarioPIC:
    def __init__(self, ruta_json_base, ruta_excel_aprendidos):
        self.ruta_json = ruta_json_base
        self.ruta_excel = ruta_excel_aprendidos
        self.gen = {}        # nombre -> género
        self.ape_set = set() # set de apellidos (búsqueda O(1))
        self.nuevos = []
        self.total_base = 0
        self.total_aprendidos_previos = 0

    def cargar(self):
        if os.path.exists(self.ruta_json):
            with open(self.ruta_json, "r", encoding="utf-8") as f:
                datos_base = json.load(f)
            for entry in datos_base:
                nombre = limpiar_nombre(entry.get("nombre", ""))
                if nombre:
                    g = str(entry.get("genero", "")).strip().upper()
                    if g == "NAN": g = ""
                    self.gen[nombre] = g
                    if entry.get("es_apellido", False):
                        self.ape_set.add(nombre)
            self.total_base = len(datos_base)

        if os.path.exists(self.ruta_excel):
            df = pd.read_excel(self.ruta_excel, engine="openpyxl")
            for rec in df.to_dict("records"):
                nombre = limpiar_nombre(rec.get("NOMBRE_BUSQUEDA", ""))
                if nombre:
                    gen_df = str(rec.get("GENERO", "")).strip().upper()
                    if gen_df == "NAN": gen_df = ""
                    # PROTECCION: No sobreescribir un género válido con vacío
                    prev = self.gen.get(nombre, "")
                    if gen_df and gen_df != "N/A":
                        self.gen[nombre] = gen_df  # Aprendido tiene género real -> usar
                    elif prev in ("", "N/A") and gen_df:
                        self.gen[nombre] = gen_df  # Prev estaba vacío y hay algo new -> usar
                    # Si gen_df es vacío y prev ya tiene género -> NO sobreescribir
                    if str(rec.get("ES_APELLIDO", "NO")).strip().upper() == "SI":
                        self.ape_set.add(nombre)
                    else:
                        self.ape_set.discard(nombre)
            self.total_aprendidos_previos = len(df)

    def guardar(self):
        if not self.nuevos: return
        registros = []
        if os.path.exists(self.ruta_excel):
            registros = pd.read_excel(self.ruta_excel, engine="openpyxl").to_dict("records")
        registros.extend(self.nuevos)
        df = pd.DataFrame(registros)
        df.to_excel(self.ruta_excel, index=False, engine="openpyxl")
        wb = load_workbook(self.ruta_excel)
        ws = wb.active; ws.title = "Aprendidos"
        for ci in range(1, 5):
            c = ws.cell(row=1, column=ci)
            c.fill = HEADER_FILL; c.font = HEADER_FONT; c.alignment = Alignment(horizontal="center")
        bc = len(registros) - len(self.nuevos)
        for idx, reg in enumerate(self.nuevos):
            rn = bc + idx + 2
            if rn <= ws.max_row:
                f = FILL_VERDE if reg.get("GENERO", "") else FILL_ROSA
                for col in range(1, 5): ws.cell(row=rn, column=col).fill = f
        for col in ws.columns:
            ml = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[get_column_letter(col[0].column)].width = ml + 4
        wb.save(self.ruta_excel)

    def consultar_genero(self, nombres_lista):
        """Búsqueda exhaustiva de género por N-gramas y fuerza bruta."""
        if not nombres_lista: return ""
        if isinstance(nombres_lista, str):
            nombres_lista = nombres_lista.split()
            
        nombres_lista = [n.strip() for n in nombres_lista if n.strip()]
        if not nombres_lista: return ""

        # 1. Búsqueda por N-gramas (de mayor tamaño a menor)
        n = len(nombres_lista)
        for tamano in range(min(4, n), 0, -1):
            for i in range(n - tamano + 1):
                candidato = " ".join(nombres_lista[i:i+tamano])
                g = self.gen.get(candidato, "")
                if g not in ("", "N/A"):
                    return g
                    
        # 2. Búsqueda directa token por token (por si la llave está diferente)
        for tok in nombres_lista:
            g = self.gen.get(tok, "")
            if g not in ("", "N/A"):
                return g
                
        # 3. Fuerza bruta total: buscar en TODO el diccionario si alguna
        # llave (nombre con género) aparece como palabra completa en la cadena.
        str_nombres = " ".join(nombres_lista)
        for nom_dic, gen_dic in self.gen.items():
            if gen_dic not in ("", "N/A") and len(nom_dic) >= 3:
                if f" {nom_dic} " in f" {str_nombres} ":
                    return gen_dic

        return ""

    def es_apellido(self, nombre): return nombre in self.ape_set

    def aprender(self, nombre, genero, es_raro):
        if not nombre: return
        # NO aprender un nombre con género vacío si ya tiene género en la base
        prev = self.gen.get(nombre, "")
        if prev and prev not in ("", "N/A"): return  # Ya tiene género real, no sobreescribir
        if nombre in self.gen and not genero: return  # Ya existe y el nuevo es vacío, no hacer nada
        if not genero and not es_raro: return  # Sin género y no es raro -> No aprender basura
        self.gen[nombre] = genero
        self.nuevos.append({"NOMBRE_BUSQUEDA": nombre, "GENERO": genero,
                            "ES_APELLIDO": "NO", "ESTADO": "Revisado" if genero else "Por Revisar"})

    def aprender_correccion(self, nombre, genero_nuevo):
        nombre = limpiar_nombre(nombre)
        if not nombre: return
        if self.gen.get(nombre, "") != genero_nuevo and genero_nuevo in ("MASCULINO", "FEMENINO", "N/A"):
            self.gen[nombre] = genero_nuevo
            self.nuevos.append({"NOMBRE_BUSQUEDA": nombre, "GENERO": genero_nuevo,
                                "ES_APELLIDO": "NO", "ESTADO": "Revisado"})


# ===================== VALIDADOR =====================
class ValidadorPIC:
    def __init__(self, header_labels):
        self.headers = [h.upper() for h in header_labels]
        self.alertas = []
        self.col_sexo = self._buscar("SEXO")
        self.col_edad = self._buscar("EDAD")
        self.col_fecha_nac = self._buscar_fecha_nacimiento()
        self.col_ciclo = self._buscar("CICLO")
        self.col_tipo_doc = self._buscar_varios(["TIPO_DOC", "TIPO DOC", "TIPO_IDE", "TIPO IDE", "TIPO DE DOC", "TIPO DE IDE"])
        self.col_num_doc = self._buscar_varios(["CEDULA", "DOCUMENTO", "IDENTIFICACION"], ignorar_kws=["TIPO"])
        self.cols_condicion = [i for i, h in enumerate(self.headers)
                               if "CONDICION" in h or "ESPECIAL" in h]

    def _buscar(self, kw):
        for i, h in enumerate(self.headers):
            if kw in h: return i
        return -1

    def _buscar_varios(self, kws, ignorar_kws=None):
        for i, h in enumerate(self.headers):
            if ignorar_kws and any(ig in h for ig in ignorar_kws):
                continue
            if any(kw in h for kw in kws): return i
        return -1

    def _buscar_fecha_nacimiento(self):
        for i, h in enumerate(self.headers):
            if "NACIMIENTO" in h: return i
        for i, h in enumerate(self.headers):
            if "FECHA" in h and "INTERVENCION" not in h: return i
        return -1

    def validar(self, rec, row_idx, labels):
        als = []
        sexo = limpiar_nombre(rec.get(labels[self.col_sexo], "")) if self.col_sexo >= 0 else ""

        # Género vs Condiciones Especiales
        for ci in self.cols_condicion:
            v = limpiar_nombre(rec.get(labels[ci], ""))
            if not v or "NINGUNA" in v or "NINGUNO" in v: continue
            for kw in KEYWORDS_FEMENINO:
                if kw in v and sexo == "MASCULINO":
                    a = {"fila": row_idx, "campo": labels[ci], "valor": str(rec.get(labels[ci], ""))[:60],
                         "esperado": "FEMENINO", "actual": sexo, "severidad": "CRITICA",
                         "msg": f"'{kw}' implica FEMENINO pero SEXO={sexo}"}
                    als.append(a); self.alertas.append(a)

        # Edad vs Fecha Nacimiento
        if self.col_edad >= 0 and self.col_fecha_nac >= 0:
            edad = extraer_edad_num(rec.get(labels[self.col_edad]))
            anio = extraer_anio_nacimiento(rec.get(labels[self.col_fecha_nac]))
            if edad >= 0 and anio > 0:
                ec = datetime.now().year - anio
                if abs(ec - edad) > 2:
                    a = {"fila": row_idx, "campo": "EDAD vs FECHA_NAC",
                         "valor": f"Edad={edad}, Nac={anio}", "esperado": f"~{ec} años",
                         "actual": str(edad), "severidad": "LEVE",
                         "msg": f"Edad {edad} no coincide con año nac. {anio} (esperado ~{ec}±2)"}
                    als.append(a); self.alertas.append(a)

        # Edad vs Ciclo Vital
        if self.col_edad >= 0 and self.col_ciclo >= 0:
            edad = extraer_edad_num(rec.get(labels[self.col_edad]))
            ciclo = limpiar_nombre(rec.get(labels[self.col_ciclo], ""))
            if edad >= 0 and ciclo:
                esp = ciclo_esperado(edad)
                if esp and esp not in ciclo:
                    a = {"fila": row_idx, "campo": "CICLO_VITAL vs EDAD",
                         "valor": f"Ciclo='{ciclo}', Edad={edad}",
                         "esperado": f"Ciclo '{esp}'", "actual": ciclo, "severidad": "LEVE",
                         "msg": f"Edad {edad} debería ser ciclo '{esp}' pero dice '{ciclo}'"}
                    als.append(a); self.alertas.append(a)

        # Validación 1 nombre o 1 apellido faltante / Nombre incompleto
        cn = self._buscar("NOMBRES")
        if cn >= 0:
            nom = limpiar_nombre(rec.get(labels[cn], ""))
            if nom and len(nom.split()) < 2:
                a = {"fila": row_idx, "campo": labels[cn], "valor": nom,
                     "esperado": "Nombres y Apellidos completos", "actual": "Solo 1 palabra", "severidad": "CRITICA",
                     "msg": "Nombre incompleto. Solo tiene una palabra."}
                als.append(a); self.alertas.append(a)

        # Validación tipo de documento
        if hasattr(self, 'col_tipo_doc') and self.col_tipo_doc >= 0:
            tdoc = str(rec.get(labels[self.col_tipo_doc], "")).strip().upper()
            if tdoc and tdoc not in ["CC", "CE", "NUIP", "TI", "PPT", "RC", "NES"]:
                a = {"fila": row_idx, "campo": labels[self.col_tipo_doc], "valor": tdoc,
                     "esperado": "CC, CE, NUIP, TI, PPT, RC o NES", "actual": "Desconocido", "severidad": "LEVE",
                     "msg": f"El tipo de documento '{tdoc}' no coincide con la convención estándar."}
                als.append(a); self.alertas.append(a)

        # Validación numero documento raro
        if hasattr(self, 'col_num_doc') and self.col_num_doc >= 0:
            doc = rec.get(labels[self.col_num_doc])
            if doc:
                sdoc = str(doc).strip()
                if len(sdoc) < 5:
                    a = {"fila": row_idx, "campo": labels[self.col_num_doc], "valor": sdoc,
                         "esperado": "Documento válido (> 4 caracteres)", "actual": "Muy corto", "severidad": "CRITICA",
                         "msg": f"El documento '{sdoc}' es sospechosamente corto."}
                    als.append(a); self.alertas.append(a)
                elif not sdoc.isdigit() and len(sdoc) > 15:
                    a = {"fila": row_idx, "campo": labels[self.col_num_doc], "valor": sdoc[:20],
                         "esperado": "Documento CE/PPT o válido", "actual": "Demasiado largo/texto", "severidad": "LEVE",
                         "msg": f"El documento tiene longitud atípica ({len(sdoc)})."}
                    als.append(a); self.alertas.append(a)

        return als


# ===================== MOTOR PRINCIPAL =====================
class CompiladorPIC:
    def __init__(self, ruta_archivo, ruta_json_base, ruta_excel_aprendidos,
                 callback_progreso=None, modo_recompilar=False):
        self.ruta_archivo = ruta_archivo
        self.cb = callback_progreso or (lambda *a: None)
        self.dic = DiccionarioPIC(ruta_json_base, ruta_excel_aprendidos)
        self.modo_recompilar = modo_recompilar
        self.stats = {"total_filas": 0, "procesadas": 0, "raras": 0, "conflictos": 0,
                      "invertidas": 0, "nuevos_aprendidos": 0, "alertas_criticas": 0, "alertas_leves": 0}

    def ejecutar(self) -> str:
        self.cb("Cargando diccionario...", 0)
        self.dic.cargar()

        base_name = re.sub(r'[/\\:?]', '_', Path(self.ruta_archivo).stem)
        if self.modo_recompilar and base_name.endswith("_LIMPIA"):
            base_name = base_name[:-7]
        folder = Path(self.ruta_archivo).parent
        if not self.modo_recompilar:
            folder = folder / base_name; folder.mkdir(exist_ok=True)
        ruta_salida = folder / f"{base_name}_LIMPIA.xlsx"

        # --- LECTURA RÁPIDA CON CALAMINE ---
        self.cb("Leyendo archivo (motor rápido)...", 5)
        labels, datos = self._leer_rapido()
        validador = ValidadorPIC(labels)

        # Re-compilación: aprender correcciones
        if self.modo_recompilar:
            self.cb("Aprendiendo correcciones humanas...", 10)
            cn = self._idx(labels, "NOMBRES"); cs = self._idx(labels, "SEXO")
            if cn >= 0 and cs >= 0:
                for rec in datos:
                    nom = limpiar_nombre(rec.get(labels[cn], ""))
                    gen = limpiar_nombre(rec.get(labels[cs], ""))
                    if nom and gen:
                        tokens = nom.split()
                        if tokens: self.dic.aprender_correccion(tokens[0], gen)

        self.stats["total_filas"] = len(datos)
        self.cb(f"Procesando {len(datos)} filas...", 15)

        cn = self._idx(labels, "NOMBRES"); cs = self._idx(labels, "SEXO")
        cn_label = labels[cn]; cs_label = labels[cs]

        # --- PROCESAMIENTO CON to_dict (SIN iterrows) ---
        filas_out = []
        for idx, rec in enumerate(datos):
            if idx % 1000 == 0:
                self.cb(f"Procesando fila {idx+1} de {len(datos)}...", 15 + int(idx/max(len(datos),1)*60))

            nom = limpiar_nombre(rec.get(cn_label, ""))
            if nom in FILAS_BASURA: continue

            rec[cn_label] = nom
            # Formatear fechas y números de documento
            for h in labels:
                hu = h.upper()
                if "FECHA" in hu and rec.get(h) is not None:
                    rec[h] = fmt_fecha(rec[h])
                elif "TIPO" in hu and any(kw in hu for kw in ["DOC", "IDE"]) and rec.get(h) is not None:
                    rec[h] = limpiar_tipo_doc(rec.get(h))
                elif any(kw in hu for kw in ["CEDULA", "DOCUMENTO", "IDENTIFICACION"]) and "TIPO" not in hu and rec.get(h) is not None:
                    rec[h] = limpiar_documento(rec.get(h))

            # Word break para nombres pegados sin espacios
            if nom and " " not in nom and len(nom) >= 6:
                vocab = set(self.dic.gen.keys()).union(self.dic.ape_set)
                nom = separar_nombres_pegados(nom, vocab)
                rec[cn_label] = nom

            tokens = nom.split()
            # Orden de Nombres / Apellidos (Corrección automática)
            inv = False
            if len(tokens) >= 2:
                # Si el primer token es un apellido y el último no lo es fuertemente
                if self.dic.es_apellido(tokens[0]) and not self.dic.es_apellido(tokens[-1]):
                    inv = True
                    aps = [t for t in tokens if self.dic.es_apellido(t)]
                    nms = [t for t in tokens if not self.dic.es_apellido(t)]
                    # Mover los apellidos al final para rectificar (Nombres Apellidos)
                    if nms and aps:
                        tokens = nms + aps
                        nom = " ".join(tokens)
                        rec[cn_label] = nom

            # Extraer canditados a Nombres y Apellidos
            # Pasamos TODOS los tokens para que el Validador de N-gramas evalúe qué parte
            # de la cadena coincide mejor con hombres o mujeres en la base de datos,
            # sin importar si lo catalogamos como "probablemente apellido".
            nms = tokens  
                
            # Variables de género existentes
            go = str(rec.get(cs_label, "")).strip().upper()
            if pd.isna(rec.get(cs_label)) or go == "NAN": go = ""
            go = limpiar_nombre(go)
            gn = GENERO_MAP.get(go, "")
            raro = go != "" and gn == "" and go not in ("N/A", "NO APLICA")

            # Cruce Exhaustivo de N-gramas (Fuerza bruta)
            gc = self.dic.consultar_genero(nms)
            conflicto = False
            if gc:
                if gn and gn != gc and gn != "N/A": conflicto = True
            else:
                p = nms[0] if nms else ""
                if p and p not in self.dic.gen:
                    self.dic.aprender(p, gn, raro)
                    gc = gn

            rec[cs_label] = gc if gc != "NAN" else ""

            # Marca para formato condicional
            marca = ""
            if gc == "" and (raro or go == ""): marca = "RARA"; self.stats["raras"] += 1
            if conflicto: marca = "CONFLICTO"; self.stats["conflictos"] += 1
            if inv: marca = "INVERTIDO"; self.stats["invertidas"] += 1

            # Validaciones cruzadas
            als = validador.validar(rec, len(filas_out) + 2, labels)
            for a in als:
                if a["severidad"] == "CRITICA":
                    marca = "CRITICA"; self.stats["alertas_criticas"] += 1
                else:
                    if marca == "": marca = "LEVE"
                    self.stats["alertas_leves"] += 1

            rec[COL_MARCA] = marca
            filas_out.append(rec)
            self.stats["procesadas"] += 1

        if not filas_out: raise ValueError("Base vacía o solo contenía basura.")
        self.stats["nuevos_aprendidos"] = len(self.dic.nuevos)

        self.cb("Guardando diccionario...", 78)
        self.dic.guardar()

        self.cb("Generando Excel de salida...", 80)
        cols_salida = labels + [COL_MARCA]
        df_out = pd.DataFrame(filas_out, columns=cols_salida)
        self._escribir_excel(df_out, ruta_salida, labels, validador.alertas)

        self.cb("¡Compilación finalizada!", 100)
        return str(ruta_salida)

    def _idx(self, labels, kw):
        for i, h in enumerate(labels):
            if kw in h.upper(): return i
        return -1

    def _leer_rapido(self):
        """Lee con calamine (ultra rápido) y detecta headers."""
        ext = Path(self.ruta_archivo).suffix.lower()
        engine = "calamine" if ext in (".xlsx", ".xls", ".xlsm") else "openpyxl"

        try:
            # Intentar leer hojas específicas
            xls = pd.ExcelFile(self.ruta_archivo, engine=engine)
            if "Datos_Limpios" in xls.sheet_names:
                df_raw = pd.read_excel(xls, sheet_name="Datos_Limpios", header=None)
            elif "COLECTIVAS" in xls.sheet_names:
                df_raw = pd.read_excel(xls, sheet_name="COLECTIVAS", header=None)
            else:
                df_raw = pd.read_excel(xls, sheet_name=0, header=None)
        except Exception:
            df_raw = pd.read_excel(self.ruta_archivo, header=None, engine="openpyxl")

        datos = df_raw.values.tolist()
        if not datos: raise ValueError("Archivo vacío.")

        # Detectar si ya tiene headers limpios (re-compilación / Datos_Limpios)
        first_vals = [limpiar_nombre(v) for v in datos[0]]
        if "NOMBRES_Y_APELLIDOS" in "_".join(first_vals).replace(" ", "_"):
            # Headers en fila 0
            labels = [limpiar_nombre(v).replace(" ", "_") if v else f"COL_{j}"
                      for j, v in enumerate(datos[0])]
            recs = [dict(zip(labels, row)) for row in datos[1:]]
            return labels, recs

        # Búsqueda dinámica
        fh = -1; cn = -1
        for i in range(min(15, len(datos))):
            for j in range(len(datos[i])):
                if limpiar_nombre(datos[i][j]) == "NOMBRES Y APELLIDOS":
                    fh = i; cn = j; break
            if fh >= 0: break
        if fh < 0: raise ValueError("'NOMBRES Y APELLIDOS' no encontrada en primeras 15 filas.")

        nc = max(len(r) for r in datos)
        labels = []
        for j in range(nc):
            t1 = limpiar_nombre(datos[fh][j] if j < len(datos[fh]) else "")
            t2 = ""
            if fh+1 < len(datos) and j < len(datos[fh+1]):
                t2 = limpiar_nombre(datos[fh+1][j])
            if t1 and t2 and t1 != t2:
                label = f"{t1}_{t2}".replace(" ", "_")
            else:
                label = (t2 if t2 else t1).replace(" ", "_")
            labels.append(label if label else f"COL_{j}")

        recs = []
        for i in range(fh + 2, len(datos)):
            r = datos[i]
            while len(r) < nc: r.append(None)
            recs.append(dict(zip(labels, r[:nc])))
        return labels, recs

    def _escribir_excel(self, df, ruta, labels, alertas_list):
        """Escribe Excel con formato condicional (no pinta celda por celda)."""
        wb = Workbook()
        ws = wb.active; ws.title = "Datos_Limpios"
        thin = Border(left=Side(style="thin"), right=Side(style="thin"),
                      top=Side(style="thin"), bottom=Side(style="thin"))

        # Columnas visibles + columna de marca oculta al final
        all_cols = labels + [COL_MARCA]
        marca_col_idx = len(all_cols)  # 1-indexed será len(labels)+1
        marca_col_letter = get_column_letter(marca_col_idx)

        # Headers
        for j, label in enumerate(all_cols, 1):
            c = ws.cell(row=1, column=j, value=label)
            c.fill = HEADER_FILL; c.font = HEADER_FONT
            c.alignment = Alignment(horizontal="center", wrap_text=False); c.border = thin

        # Datos
        self.cb("Escribiendo datos...", 82)
        for i, rec in enumerate(df.to_dict("records"), 2):
            for j, col in enumerate(all_cols, 1):
                c = ws.cell(row=i, column=j, value=rec.get(col, ""))
                c.alignment = Alignment(wrap_text=False); c.border = thin
            if i % 5000 == 0:
                self.cb(f"Escribiendo fila {i}...", 82 + int((i/len(df))*10))

        last_row = len(df) + 1
        data_range = f"A2:{get_column_letter(len(all_cols))}{last_row}"
        visible_range = f"A2:{get_column_letter(len(labels))}{last_row}"

        # --- FORMATO CONDICIONAL (en vez de pintar celda por celda) ---
        self.cb("Aplicando formatos...", 93)
        for i in range(2, last_row + 1):
            row_range = f"A{i}:{get_column_letter(len(labels))}{i}"
            formula = f'${marca_col_letter}{i}'
            # Cada fila con su formato según la marca
            ws.conditional_formatting.add(row_range,
                CellIsRule(operator="equal", formula=['"CRITICA"'], fill=FILL_ROJO_F))
            ws.conditional_formatting.add(row_range,
                CellIsRule(operator="equal", formula=['"LEVE"'], fill=FILL_AMARILLO))
            ws.conditional_formatting.add(row_range,
                CellIsRule(operator="equal", formula=['"CONFLICTO"'], fill=FILL_ROJO))
            ws.conditional_formatting.add(row_range,
                CellIsRule(operator="equal", formula=['"INVERTIDO"'], fill=FILL_MORADO))
            ws.conditional_formatting.add(row_range,
                CellIsRule(operator="equal", formula=['"RARA"'], fill=FILL_NARANJA))

        # Ocultar columna de marca
        ws.column_dimensions[marca_col_letter].hidden = True

        # Tabla
        from openpyxl.worksheet.table import Table, TableStyleInfo
        ref = f"A1:{get_column_letter(len(labels))}{last_row}"
        tabla = Table(displayName="BaseLimpiaPIC", ref=ref)
        tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
                                              showLastColumn=False, showRowStripes=True)
        ws.add_table(tabla)

        # Auto-ancho (solo primeras 50 filas para velocidad)
        for col_cells in ws.iter_cols(min_col=1, max_col=len(labels)):
            ml = 10
            for cell in col_cells[:50]:
                if cell.value: ml = max(ml, len(str(cell.value)))
            ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(ml+3, 50)

        # Hojas adicionales
        self.cb("Creando análisis...", 95)
        self._crear_analisis(wb, df, labels)
        self._crear_alertas(wb, alertas_list)
        self._crear_resumen(wb)

        wb.save(str(ruta))

    def _crear_analisis(self, wb, df, labels):
        ws = wb.create_sheet("Analisis_Dinamico")
        cs_idx = self._idx(labels, "SEXO"); cn_idx = self._idx(labels, "NOMBRES")
        if cs_idx < 0 or cn_idx < 0: return
        cn = labels[cn_idx]; cs = labels[cs_idx]

        ws.cell(row=1, column=1, value="ANÁLISIS POR SEXO").font = Font(size=14, bold=True, color="FF4472C4")
        ws.merge_cells("A1:C1")
        conteo = df[cs].fillna("(VACÍO)").value_counts()
        for c in range(1,4):
            ws.cell(row=3, column=c).fill = HEADER_FILL; ws.cell(row=3, column=c).font = HEADER_FONT
        ws.cell(row=3,column=1,value="SEXO"); ws.cell(row=3,column=2,value="CANTIDAD")
        ws.cell(row=3,column=3,value="PORCENTAJE")
        total = len(df)
        for i,(s,cnt) in enumerate(conteo.items(), 4):
            ws.cell(row=i,column=1,value=str(s)); ws.cell(row=i,column=2,value=cnt)
            ws.cell(row=i,column=3,value=f"{cnt/total*100:.1f}%")
        rt = 4+len(conteo)
        ws.cell(row=rt,column=1,value="TOTAL").font=Font(bold=True)
        ws.cell(row=rt,column=2,value=total).font=Font(bold=True)

        sr=rt+3
        ws.cell(row=sr,column=1,value="TOP 20 NOMBRES").font=Font(size=14,bold=True,color="FF4472C4")
        cn_top = df[cn].fillna("").value_counts().head(20)
        for c in range(1,5):
            ws.cell(row=sr+2,column=c).fill=HEADER_FILL; ws.cell(row=sr+2,column=c).font=HEADER_FONT
        ws.cell(row=sr+2,column=1,value="#"); ws.cell(row=sr+2,column=2,value="NOMBRE")
        ws.cell(row=sr+2,column=3,value="REPETICIONES"); ws.cell(row=sr+2,column=4,value="SEXO")
        for i,(n,cnt) in enumerate(cn_top.items(), sr+3):
            ws.cell(row=i,column=1,value=i-sr-2); ws.cell(row=i,column=2,value=str(n))
            ws.cell(row=i,column=3,value=cnt)
            sm = df[df[cn]==n][cs].mode()
            ws.cell(row=i,column=4,value=str(sm.iloc[0]) if len(sm)>0 else "")
        for col in ws.columns:
            ml = max((len(str(c.value or "")) for c in col[:50]), default=10)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(ml+4,50)

    def _crear_alertas(self, wb, als):
        ws = wb.create_sheet("Alertas")
        ws.cell(row=1,column=1,value="ALERTAS DE INCONSISTENCIA").font=Font(size=14,bold=True,color="FFFF0000")
        ws.merge_cells("A1:F1")
        hs = ["FILA","CAMPO","VALOR ACTUAL","ESPERADO","SEVERIDAD","DESCRIPCIÓN"]
        for j,h in enumerate(hs,1):
            c=ws.cell(row=3,column=j,value=h); c.fill=HEADER_FILL; c.font=HEADER_FONT
        for i,a in enumerate(als,4):
            ws.cell(row=i,column=1,value=a.get("fila",""))
            ws.cell(row=i,column=2,value=a.get("campo",""))
            ws.cell(row=i,column=3,value=str(a.get("valor",""))[:80])
            ws.cell(row=i,column=4,value=a.get("esperado",""))
            sev=a.get("severidad","")
            ws.cell(row=i,column=5,value=sev)
            ws.cell(row=i,column=5).fill = FILL_ROJO_F if sev=="CRITICA" else FILL_AMARILLO
            ws.cell(row=i,column=6,value=a.get("msg",""))
        if not als:
            ws.cell(row=4,column=1,value="✅ Sin inconsistencias.").font=Font(size=12,color="FF00B050")
        for col in ws.columns:
            ml = max((len(str(c.value or "")) for c in col[:100]), default=10)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(ml+4,60)

    def _crear_resumen(self, wb):
        ws = wb.create_sheet("Resumen_y_Leyenda")
        ws.cell(row=1,column=1,value="RESUMEN DE COMPILACIÓN").font=Font(size=16,bold=True,color="FF4472C4")
        ws.merge_cells("A1:C1")
        datos = [
            ("Total filas originales", self.stats["total_filas"]),
            ("Filas procesadas", self.stats["procesadas"]),
            ("Filas descartadas", self.stats["total_filas"]-self.stats["procesadas"]),
            ("",""),
            ("Diccionario base (JSON)", self.dic.total_base),
            ("Aprendidos previos", self.dic.total_aprendidos_previos),
            ("Nuevos aprendidos", self.stats["nuevos_aprendidos"]),
            ("",""),
            ("Sin género (naranja)", self.stats["raras"]),
            ("Conflictos género (rojo claro)", self.stats["conflictos"]),
            ("Invertidos (morado)", self.stats["invertidas"]),
            ("",""),
            ("🔴 Alertas CRÍTICAS", self.stats["alertas_criticas"]),
            ("🟡 Alertas leves", self.stats["alertas_leves"]),
        ]
        for i,(l,v) in enumerate(datos,3):
            ws.cell(row=i,column=1,value=l).font = Font(bold=True) if l else Font()
            ws.cell(row=i,column=2,value=v if l else "")
        ws.column_dimensions["A"].width=35; ws.column_dimensions["B"].width=15

        r = 3+len(datos)+2
        ws.cell(row=r,column=1,value="LEYENDA DE COLORES").font=Font(size=14,bold=True,color="FF4472C4")
        ws.merge_cells(f"A{r}:C{r}"); r+=1
        for c in range(1,4):
            ws.cell(row=r,column=c).fill=HEADER_FILL; ws.cell(row=r,column=c).font=HEADER_FONT
        ws.cell(row=r,column=1,value="COLOR"); ws.cell(row=r,column=2,value="NOMBRE")
        ws.cell(row=r,column=3,value="SIGNIFICADO"); r+=1
        for hex_c, nombre, desc in LEYENDA_COLORES:
            f = PatternFill(start_color=hex_c, end_color=hex_c, fill_type="solid")
            ws.cell(row=r,column=1,value="██████").fill=f
            ws.cell(row=r,column=2,value=nombre).font=Font(bold=True)
            ws.cell(row=r,column=3,value=desc); r+=1
        ws.column_dimensions["C"].width=60


# ===================== INTERFAZ GRÁFICA =====================
class AppPIC:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("📊 Compilador PIC")
        self.root.geometry("640x560")
        self.root.resizable(False, False)
        self.root.configure(bg="#1e1e2e")
        self._crear_interfaz()
        self.ruta_archivo = ""; self.ruta_salida = ""

    def _crear_interfaz(self):
        style = ttk.Style(); style.theme_use("clam")
        style.configure("Main.TFrame", background="#1e1e2e")
        style.configure("Title.TLabel", background="#1e1e2e", foreground="#cdd6f4", font=("Segoe UI",18,"bold"))
        style.configure("Sub.TLabel", background="#1e1e2e", foreground="#a6adc8", font=("Segoe UI",10))
        style.configure("Status.TLabel", background="#1e1e2e", foreground="#f9e2af", font=("Segoe UI",10))
        style.configure("Path.TLabel", background="#313244", foreground="#94e2d5", font=("Consolas",9), padding=8)
        style.configure("Accent.TButton", font=("Segoe UI",11,"bold"), padding=10)
        style.configure("Recomp.TButton", font=("Segoe UI",10,"bold"), padding=8)
        style.configure("green.Horizontal.TProgressbar", troughcolor="#313244", background="#a6e3a1", thickness=20)

        f = ttk.Frame(self.root, style="Main.TFrame", padding=25)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="📊 Compilador PIC", style="Title.TLabel").pack(pady=(5,2))
        ttk.Label(f, text="Limpieza, validación y alertas inteligentes", style="Sub.TLabel").pack(pady=(0,15))

        self.btn_sel = ttk.Button(f, text="📂 Seleccionar Archivo PIC",
                                   command=self._seleccionar, style="Accent.TButton")
        self.btn_sel.pack(fill="x", pady=3)
        self.lbl_ruta = ttk.Label(f, text="Ningún archivo seleccionado", style="Path.TLabel")
        self.lbl_ruta.pack(fill="x", pady=(8,3))
        self.progreso = ttk.Progressbar(f, style="green.Horizontal.TProgressbar", length=400, mode="determinate")
        self.progreso.pack(fill="x", pady=(12,3))
        self.lbl_status = ttk.Label(f, text="Esperando archivo...", style="Status.TLabel")
        self.lbl_status.pack(pady=3)
        self.btn_run = ttk.Button(f, text="🚀 Compilar Base PIC",
                                   command=self._ejecutar, style="Accent.TButton", state="disabled")
        self.btn_run.pack(fill="x", pady=(12,3))
        self.btn_recomp = ttk.Button(f, text="🔄 Re-compilar (Aprender de correcciones)",
                                      command=self._recompilar, style="Recomp.TButton", state="disabled")
        self.btn_recomp.pack(fill="x", pady=3)
        self.btn_abrir = ttk.Button(f, text="📁 Abrir Carpeta de Resultados",
                                     command=self._abrir, style="Accent.TButton", state="disabled")
        self.btn_abrir.pack(fill="x", pady=3)

    def _seleccionar(self):
        r = filedialog.askopenfilename(title="Seleccione la base PIC",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")])
        if r:
            self.ruta_archivo = r
            self.lbl_ruta.configure(text=os.path.basename(r))
            self.btn_run.configure(state="normal"); self.btn_recomp.configure(state="normal")
            self.lbl_status.configure(text="✅ Archivo listo.")

    def _prog(self, msg, pct):
        self.progreso["value"] = pct
        self.lbl_status.configure(text=msg)
        self.root.update_idletasks()

    def _get_rutas(self):
        rj = resource_path(NOMBRE_JSON_BASE)
        db = os.path.dirname(sys.executable) if hasattr(sys,'_MEIPASS') else os.path.dirname(os.path.abspath(__file__))
        return rj, os.path.join(db, NOMBRE_EXCEL_APRENDIDOS)

    def _ejecutar(self): self._run(False)
    def _recompilar(self): self._run(True)

    def _run(self, recomp):
        if not self.ruta_archivo: return
        for b in (self.btn_run, self.btn_sel, self.btn_recomp, self.btn_abrir):
            b.configure(state="disabled")
        try:
            rj, re_ = self._get_rutas()
            modo = "Re-compilación" if recomp else "Compilación"
            comp = CompiladorPIC(self.ruta_archivo, rj, re_, self._prog, recomp)
            self.ruta_salida = comp.ejecutar()
            s = comp.stats
            msg = (f"✅ ¡{modo} Finalizada!\n\n"
                   f"📊 Filas: {s['procesadas']} de {s['total_filas']}\n"
                   f"🟠 Sin género: {s['raras']}  🔴 Conflictos: {s['conflictos']}\n"
                   f"🟣 Invertidos: {s['invertidas']}  📗 Aprendidos: {s['nuevos_aprendidos']}\n\n"
                   f"🔴 Alertas críticas: {s['alertas_criticas']}\n"
                   f"🟡 Alertas leves: {s['alertas_leves']}\n\n{self.ruta_salida}")
            messagebox.showinfo(f"{modo} Exitosa", msg)
            self.btn_abrir.configure(state="normal")
            self.lbl_status.configure(text=f"✅ ¡{modo} completada!")
        except Exception as e:
            messagebox.showerror("Error", f"Error:\n\n{str(e)}")
            self.lbl_status.configure(text=f"❌ Error: {str(e)[:60]}")
            self.progreso["value"] = 0
        finally:
            for b in (self.btn_run, self.btn_sel, self.btn_recomp):
                b.configure(state="normal")

    def _abrir(self):
        if self.ruta_salida: os.startfile(os.path.dirname(self.ruta_salida))

    def run(self): self.root.mainloop()


if __name__ == "__main__":
    app = AppPIC()
    app.run()
