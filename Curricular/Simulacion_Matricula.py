import pandas as pd
import os
import sys

# ==========================================
# 1. CONFIGURACIÓN Y RUTAS
# ==========================================
print(">>> INICIANDO SISTEMA DE MATRÍCULA (CONFIGURACIÓN EXACTA)...")
CARPETA_ACTUAL = os.path.dirname(os.path.abspath(__file__))
sys.path.append(CARPETA_ACTUAL)

ARCHIVOS = {
    "historia": "Historias_academicas3.xlsx",
    "avances": "Avances_puntaje.xlsx",
    "promedios": "Promedios_DB.xlsx",
    "salida": "Proyeccion_Horario_Final.xlsx"
}

# ==========================================
# 2. FUNCIONES UTILITARIAS
# ==========================================
def limpiar_codigo(valor):
    """Limpia códigos (ej: 2015880.0 -> '2015880')."""
    if pd.isna(valor): return None
    texto = str(valor).strip()
    if texto.endswith('.0'): texto = texto[:-2]
    return texto

def limpiar_nota(valor):
    """Convierte nota a float. Si dice 'APROBADA', devuelve 5.0"""
    if pd.isna(valor): return 0.0
    val_str = str(valor).upper().strip().replace(',', '.')
    if 'APR' in val_str: return 5.0 # Asumimos aprobada
    try:
        return float(val_str)
    except:
        return 0.0

def get_slots(grupo_info):
    """Extrae horario del grupo para detectar cruces."""
    slots = set()
    for k, v in grupo_info.items():
        if k.startswith('Sesion') and isinstance(v, tuple):
            dia, (ini, fin) = v
            # Normalizar día
            dia = dia.lower().replace('é','e').replace('á','a') 
            for h in range(ini, fin): slots.add((dia, h))
    return slots

# ==========================================
# 3. CARGA DE ARCHIVOS .PY (MALLA, HORARIOS, REQUISITOS)
# ==========================================
try:
    from malla_FCA import malla_curricular, optativas_produccion
    from Horarios_pregrado import horarios
    from prerequisitos_corregido import prerequisitos
    
    # --- A. INDEXAR MALLA POR CÓDIGO ---
    # Estructura final: {'2015880': {'nombre': 'Agroclimatología', 'semestre': 4...}}
    malla_cods = {}
    for nombre, info in {**malla_curricular, **optativas_produccion}.items():
        cod = limpiar_codigo(info.get('codigo'))
        if cod:
            malla_cods[cod] = {**info, 'nombre_real': nombre}
            
    print(f"[OK] Malla cargada: {len(malla_cods)} asignaturas con código.")

    # --- B. INDEXAR HORARIOS POR CÓDIGO ---
    # Buscamos el código dentro de la lista de grupos
    horarios_cods = {}
    for nombre, lista_grupos in horarios.items():
        if not lista_grupos or not isinstance(lista_grupos, list): continue
        
        # Intentar sacar código del primer grupo
        cod_enc = None
        grupo_ejemplo = lista_grupos[0]
        # Posibles llaves donde se esconde el código en Horarios_pregrado.py
        for key in ['codigo', 'cod_asignatura', 'id_asignatura', 'cod']:
            if key in grupo_ejemplo:
                cod_enc = grupo_ejemplo[key]
                break
        
        if cod_enc:
            c_limpio = limpiar_codigo(cod_enc)
            horarios_cods[c_limpio] = lista_grupos
            
    print(f"[OK] Horarios cargados: {len(horarios_cods)} asignaturas indexadas por código.")

except ImportError as e:
    print(f"[ERROR FATAL] Faltan los scripts .py: {e}")
    sys.exit()

# ==========================================
# 4. CARGA DE EXCEL (CON NOMBRES EXACTOS)
# ==========================================
print(">>> CARGANDO EXCEL...")

# --- 1. HISTORIA ACADÉMICA ---
# Columnas: "nombre","documento","codigo_asignatura","asignatura"","nota"
try:
    df_hist = pd.read_excel(os.path.join(CARPETA_ACTUAL, ARCHIVOS['historia']))
    # Normalizamos un poco los nombres de columnas por si acaso hay espacios extra
    df_hist.columns = [c.strip().lower().replace('"','') for c in df_hist.columns]
    
    # Mapeo estricto
    df_hist.rename(columns={
        'codigo_asignatura': 'cod_mat',
        'documento': 'doc',
        'nota': 'calificacion',
        'nombre': 'nombre_est'
    }, inplace=True)
    
    df_hist['doc'] = df_hist['doc'].apply(limpiar_codigo)
    df_hist['cod_mat'] = df_hist['cod_mat'].apply(limpiar_codigo)
    
    ids_estudiantes = df_hist['doc'].unique()
    print(f"    -> Historia leída: {len(ids_estudiantes)} estudiantes.")
    
except Exception as e:
    print(f"[ERROR] En Historias_academicas.xlsx: {e}")
    sys.exit()

# --- 2. AVANCES Y PROMEDIOS ---
info_estudiantes = {} # Diccionario maestro {doc: {avance, matriculas, promedio}}

try:
    # Avances: "Documento","Nombre","Número de Matrículas","Porcentaje de Avance"
    df_av = pd.read_excel(os.path.join(CARPETA_ACTUAL, ARCHIVOS['avances']))
    df_av.columns = [c.strip().lower() for c in df_av.columns] # todo a minusculas
    
    # Buscar columna de avance (a veces viene como "porcentaje...", a veces "avance")
    col_avance = next((c for c in df_av.columns if "avance" in c), None)
    col_matr = next((c for c in df_av.columns if "matricula" in c), None)
    
    df_av['documento'] = df_av['documento'].apply(limpiar_codigo)
    
    for _, row in df_av.iterrows():
        doc = row['documento']
        # Limpieza de porcentaje (ej: 45% -> 45.0)
        av_raw = row[col_avance] if col_avance else 0
        try:
            if isinstance(av_raw, str) and '%' in av_raw:
                av_val = float(av_raw.replace('%','').replace(',','.'))
            else:
                av_val = float(str(av_raw).replace(',','.')) * 100 if float(str(av_raw).replace(',','.')) < 1.0 else float(str(av_raw).replace(',','.'))
        except: av_val = 0
            
        mat_val = row[col_matr] if col_matr else 0
        
        info_estudiantes[doc] = {'avance': av_val, 'matriculas': mat_val, 'promedio': 0}

    # Promedios: "nombre", "documento","promedio_academico"
    df_prom = pd.read_excel(os.path.join(CARPETA_ACTUAL, ARCHIVOS['promedios']))
    df_prom.columns = [c.strip().lower() for c in df_prom.columns]
    col_prom = next((c for c in df_prom.columns if "promedio" in c), None)
    
    df_prom['documento'] = df_prom['documento'].apply(limpiar_codigo)
    
    for _, row in df_prom.iterrows():
        doc = row['documento']
        prom_val = row[col_prom] if col_prom else 0
        if doc in info_estudiantes:
            info_estudiantes[doc]['promedio'] = prom_val
        else:
            info_estudiantes[doc] = {'avance': 0, 'matriculas': 0, 'promedio': prom_val}
            
except Exception as e:
    print(f"[ALERTA] Error leyendo datos secundarios (Avance/Promedio): {e}")
    # Continuamos, asumimos ceros

# ==========================================
# 5. SIMULACIÓN
# ==========================================
resultados = []
print(">>> EJECUTANDO INSCRIPCIÓN...")

for doc in ids_estudiantes:
    # Datos Estudiante
    datos_est = info_estudiantes.get(doc, {'avance': 0, 'matriculas': 0, 'promedio': 0})
    subset_hist = df_hist[df_hist['doc'] == doc]
    
    # Obtener nombre (tomamos el primero que aparezca)
    nombre_est = subset_hist['nombre_est'].iloc[0] if not subset_hist.empty else "Desconocido"
    
    # 1. DETERMINAR MATERIAS APROBADAS (POR CÓDIGO)
    aprobadas = set()
    for _, row in subset_hist.iterrows():
        nota = limpiar_nota(row['calificacion'])
        if nota >= 3.0:
            aprobadas.add(row['cod_mat'])
            
    # 2. BUSCAR CANDIDATAS EN LA MALLA
    candidatas = []
    
    for cod_malla, info_malla in malla_cods.items():
        # A. Si ya la aprobó, siguiente
        if cod_malla in aprobadas: continue
        
        nombre_materia = info_malla['nombre_real']
        semestre = info_malla.get('semestre', 99)
        if semestre is None: semestre = 99
        
        # B. VERIFICAR PRERREQUISITOS
        # En prerequisitos_corregido.py: {'NombreMateria': [[('ReqName', 'CODIGO_REQ')], 'AND']}
        # Usaremos el CÓDIGO que viene en la tupla del prerrequisito.
        cumple_requisitos = True
        
        if nombre_materia in prerequisitos:
            req_bloque = prerequisitos[nombre_materia]
            # Estructura usual: [ [('Nom', 'COD')], [('Nom', 'COD')], 'AND' ]
            # Simplificación: Iteramos todo buscando tuplas
            
            lista_reqs = req_bloque[:-1] if isinstance(req_bloque[-1], str) else req_bloque
            
            # Lógica AND (debe cumplir todas las sublistas)
            for sublista in lista_reqs:
                # Cada sublista puede ser OR (varias opciones) o única.
                # Si CUALQUIERA de la sublista está aprobada, ese requisito se cumple.
                sub_cumple = False
                for (r_nom, r_cod) in sublista:
                    r_cod_clean = limpiar_codigo(r_cod)
                    # Chequeo maestro: ¿Está el código del requisito en las aprobadas?
                    if r_cod_clean == 'None' or r_cod_clean is None: # Caso "Ninguno"
                        sub_cumple = True
                    elif r_cod_clean in aprobadas:
                        sub_cumple = True
                    
                if not sub_cumple:
                    cumple_requisitos = False
                    break
        
        if cumple_requisitos:
            candidatas.append({
                'codigo': cod_malla,
                'nombre': nombre_materia,
                'semestre': semestre
            })
            
    # Ordenar por semestre (prioridad académica)
    candidatas.sort(key=lambda x: x['semestre'])
    
    # 3. INTENTO DE INSCRIPCIÓN
    horario_ocupado = set()
    creditos_inscritos = 0 # Opcional: Limitar créditos
    
    for mat in candidatas:
        cod_target = mat['codigo']
        
        # Buscar en Horarios (usando el diccionario indexado por código)
        grupos_disponibles = horarios_cods.get(cod_target)
        
        estado = "Pendiente"
        grupo_final = ""
        
        if not grupos_disponibles:
            estado = "No Ofertada"
        else:
            inscrito = False
            for g in grupos_disponibles:
                cupos = g.get('cupos_ofertados', 0)
                if cupos > 0:
                    slots = get_slots(g)
                    # Verificar cruce
                    if horario_ocupado.isdisjoint(slots):
                        # ¡INSCRIPCIÓN EXITOSA!
                        g['cupos_ofertados'] -= 1 # Restar cupo
                        horario_ocupado.update(slots)
                        estado = "Inscrita"
                        grupo_final = str(g.get('Grupo', 1))
                        inscrito = True
                        break # Pasamos a la siguiente materia
            
            if not inscrito:
                total_cupos = sum(g.get('cupos_ofertados', 0) for g in grupos_disponibles)
                if total_cupos == 0:
                    estado = "Sin Cupo"
                else:
                    estado = "Cruce Horario"
        
        # Guardar en reporte (Solo inscritas y problemas, o todo si quieres)
        if estado != "Pendiente":
            resultados.append({
                "Documento": doc,
                "Nombre Estudiante": nombre_est,
                "Código Asignatura": cod_target,
                "Asignatura": mat['nombre'],
                "Semestre": mat['semestre'],
                "Grupo": grupo_final,
                "Estado": estado,
                "Avance %": datos_est['avance'],
                "Matrículas": datos_est['matriculas']
            })

# ==========================================
# 6. EXPORTAR RESULTADOS
# ==========================================
df_out = pd.DataFrame(resultados)

if not df_out.empty:
    # Ordenar salida: Primero los de mayor avance
    df_out.sort_values(by=['Avance %', 'Documento', 'Semestre'], ascending=[False, True, True], inplace=True)
    
    ruta_salida = os.path.join(CARPETA_ACTUAL, ARCHIVOS['salida'])
    df_out.to_excel(ruta_salida, index=False)
    print(f"\n>>> ¡PROCESO COMPLETADO!")
    print(f"    Archivo generado: {ARCHIVOS['salida']}")
    print(f"    Total registros: {len(df_out)}")
else:
    print("\n[ALERTA] No se generaron registros. Verifica que los CÓDIGOS en Historia coincidan con la Malla.")