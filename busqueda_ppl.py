import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
import seaborn as sns
import pyodbc
import re

def eliminar_duplicados_texto(texto):
    if pd.isna(texto):
        return texto
    # Dividir por ' | ' y eliminar duplicados manteniendo el orden
    partes = str(texto).split(' | ')
    partes_unicas = []
    for parte in partes:
        if parte not in partes_unicas:
            partes_unicas.append(parte)
    return ' | '.join(partes_unicas)
def consolidar_expedientes(df_period):
    agg_dict = {
        'FechaInicio': 'first',
        'Personas': 'first',
        'Recepcion': 'first',
        'LugarProcedencia': 'first',
        'Autoridad': lambda x: ', '.join(x.dropna().unique()),
        'DireccionMunicipal': lambda x: ', '.join(x.dropna().unique()),
        'Hecho': lambda x: eliminar_duplicados_texto(' | '.join(x.dropna().unique())),
        'Observaciones': lambda x: ' | '.join(x.dropna().unique()),
        'Motivo': lambda x: ' | '.join(x.dropna().unique()),
        'Conclusión': 'first',
        'Alias_Conclusión': 'first',
        'F_Conclusion': 'first',
        'Organismo emisor': 'first',
    }
    for col in df_period.columns:
        if col not in agg_dict and col != 'Expediente':
            if df_period[col].dtype == 'object':
                agg_dict[col] = lambda x: ', '.join(str(val) for val in x.dropna().unique() if val not in ['', None])
            else:
                agg_dict[col] = 'first'
    df_consolidado = df_period.groupby('Expediente').agg(agg_dict).reset_index()
    return df_consolidado

def determinar_quien_presenta(expediente_df, ampliado_df):
    # Filtrar registros del expediente actual en q_ampliado
    registros_ampliado = ampliado_df[ampliado_df['Expediente'] == expediente_df['Expediente']]
    # Si no hay registros en ampliado, usar la lógica original
    if len(registros_ampliado) == 0:
        quien_presenta = 'El agraviado (PPL)'
        return quien_presenta
    
    # Si solo tiene un registro en q_ampliado
    if len(registros_ampliado) == 1:
        return 'El agraviado (PPL)'
    
    # Si tiene más de 1 registro
    # Obtener valores únicos de Quejoso/Agraviado (asumiendo que el campo se llama así)
    # Necesitamos conocer el nombre exacto del campo, asumiré que es 'Quejoso' o 'Agraviado'
    # Verificamos primero los nombres de columnas disponibles
    quejoso_col = None
    for col in ['Quejoso/Agraviado', 'Quejoso', 'Agraviado', 'Tipo_Quejoso']:
        if col in registros_ampliado.columns:
            quejoso_col = col
            break
    
    # Si no encontramos la columna, usar lógica original
    if quejoso_col is None:
        return 'El agraviado (PPL)'
    
    # Obtener valores únicos del campo Quejoso/Agraviado
    valores_quejoso = registros_ampliado[quejoso_col].dropna().unique()
    valores_quejoso = [str(v).strip().lower() for v in valores_quejoso]
    
    # Verificar si solo contiene "agraviada" o solo contiene "quejosa"
    solo_agraviada = all('agraviada' in v or v == 'agraviada' for v in valores_quejoso)
    solo_quejosa = all('quejosa' in v or v == 'quejosa' for v in valores_quejoso)
    
    if solo_agraviada or solo_quejosa:
        return 'El agraviado (PPL)'
    
    # Verificar si hay mezcla de "quejosa" y "agraviada"
    tiene_quejosa = any('quejosa' in v or v == 'quejosa' for v in valores_quejoso)
    tiene_agraviada = any('agraviada' in v or v == 'agraviada' for v in valores_quejoso)
    
    if tiene_quejosa and tiene_agraviada:
        # Verificar si hay registros de "quejosa" que tengan "abogado", "abogada" o "defensor" en Actividad
        actividad_col = None
        for col in ['Actividad', 'Ocupacion', 'Profesion']:
            if col in registros_ampliado.columns:
                actividad_col = col
                break
        
        if actividad_col:
            # Filtrar registros que sean "quejosa" (o contengan "quejosa")
            registros_quejosa = registros_ampliado[
                registros_ampliado[quejoso_col].str.contains('quejosa', case=False, na=False)
            ]
            
            # Verificar si alguno tiene palabras relacionadas con abogado/defensor en Actividad
            palabras_abogado = ['abogado', 'abogada', 'defensor', 'defensora', 'jurídico', 'legal']
            tiene_representante = any(
                any(palabra in str(act).lower() for palabra in palabras_abogado if pd.notna(act))
                for act in registros_quejosa[actividad_col]
            )
            
            if tiene_representante:
                return 'Representante Legal'
        
        return 'Familiar'
    
    # Caso por defecto
    return 'El agraviado (PPL)'

# CARGAR Y PROCESAR DATOS
print("="*60)
print("Cargando tablas base desde Access...")
print("="*60)
archivo_access = 'D:/concentrado 2000-2025.mdb'
conn_str = (
    r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
    r'DBQ=' + archivo_access + ';'
)
conn = pyodbc.connect(conn_str)
quejas = pd.read_sql("SELECT * FROM [Quejas]", conn)
expediente = pd.read_sql("SELECT * FROM [Expediente]", conn)
q_motivo = pd.read_sql("SELECT * FROM [Quejas_Motivos]", conn)
q_ampliado = pd.read_sql("SELECT * FROM [Quejosos_Ampliado]", conn)
conn.close()
print("="*60)
print("Tablas base cargadas desde Access")
print("="*60)

# Merge
df = pd.merge(
    quejas,
    expediente,
    left_on='Expediente',
    right_on='Expediente',
    how='inner',
    suffixes=('', '_expediente')
)
df = pd.merge(
    df,
    q_motivo,
    left_on='Expediente',
    right_on='Expediente',
    how='left',
    suffixes=('', '_motivo')
)
print(df.columns.to_list())
df['FechaInicio'] = pd.to_datetime(df['FechaInicio'], errors='coerce')
df = df[df['Expediente'].str.contains("/2025", na=False)]
df = df.sort_values(['FechaInicio', 'Expediente'])

# filtro hecho
palabras_hecho = ['privada']
cond1 = df['Hecho'].str.contains('|'.join(palabras_hecho), case=False, na=False, regex=True)
# filtro Grupo vulnerable
palabras_GV = '09'
cond2 = False
cond2 = cond2 | df['Observaciones'].str.contains(palabras_GV, case=False, na=False, regex=True)
cond3 = False
cond3 = cond3 | df['GrupoVulnerable'].str.contains(palabras_GV, case=False, na=False, regex=True)
cond4 = False
cond4 = cond4 | df['GrupoVulnerable_expediente'].str.contains(palabras_GV, case=False, na=False, regex=True)

# condicion que cumpla las palabras en hechos o en Observaciones o Grupo Vulnerable
df = df[cond1 | cond2 | cond3]

df = df[
    ['Expediente', 'FechaInicio', 'Personas', 'Recepcion', 'LugarProcedencia', 'Autoridad', 'DireccionMunicipal', 'Hecho',
     'Observaciones', 'Motivo', 'Conclusión', 'Alias_Conclusión', 'F_Conclusion', 'Organismo emisor']
    ].drop_duplicates()
df = df.reset_index(drop=True)
df = consolidar_expedientes(df)

# Formato CNDH
dict_recepciones = {
    'Correo Electrónico': 'Internet (Correo Electrónico, APP, Email, Páginas de OPDH, etc.)',
    'Videoconferencia': 'Internet (Correo Electrónico, APP, Email, Páginas de OPDH, etc.)',
    'Escrita' : 'Escrito (Actas, Oficios, Cartas, Correspondencia, etc.)',
    'Correo postal' : 'Escrito (Actas, Oficios, Cartas, Correspondencia, etc.)',
    'SIPRODHEG' : 'Internet (Correo Electrónico, APP, Email, Páginas de OPDH, etc.)',
    'Personal' : 'Otra',
    'Denuncia en Línea' : 'Internet (Correo Electrónico, APP, Email, Páginas de OPDH, etc.)',
    'Oficiosa': 'Nota Periodística',
    'Telefónica': 'Llamada Telefónica',
    'Correo Postal': 'Escrito (Actas, Oficios, Cartas, Correspondencia, etc.)',
    'Visita': 'Durante la visita de los OLPDH al Centro Penitienciario',
    'VISTA': 'VISTA',
    'Email': 'Internet (Correo Electrónico, APP, Email, Páginas de OPDH, etc.)',
    'En físico': 'Escrito (Actas, Oficios, Cartas, Correspondencia, etc.)',
    }
dict_causal={
    'En trámite': '',
    'Recomendación': 'Recomendación',
    'Sobreseimiento por solución en el trámite': 'Solución durante el trámite',
    'No admisión por falta de materia': 'Improcedente (Incompetencia, Falta de elementos, No existe materia, Inadmisible, etc.)',
    'No Recomendación': 'No violatorio a derechos humanos',
    'Sobreseimiento por desistimiento': 'Desistimiento',
    'No admisión por falta de materia (desinterés)': 'Falta de interés (No ratificar, No presentarse)',
    'Sobreseimiento por falta de materia (desinterés)': 'Falta de interés (No ratificar, No presentarse)',
    'Sobreseimiento por acumulación': 'Acumulación',
    'No admisión por desistimiento': 'Desistimiento',
    'No admisión por extemporaneidad': 'Improcedente (Incompetencia, Falta de elementos, No existe materia, Inadmisible, etc.)',
    'Sobreseimiento por falta de materia': 'Se archivo',
    'No admisión por incompetencia, remitido a la CNDH': 'Envió a la CNDH',
    'No admisión por incompetencia asunto jurisdiccional (remitido al Consejo del Poder Judicial)': 'Improcedente (Incompetencia, Falta de elementos, No existe materia, Inadmisible, etc.)',
    'No admisión por incompetencia (asunto jurisdiccional)': 'Improcedente (Incompetencia, Falta de elementos, No existe materia, Inadmisible, etc.)',
    'Sobreseimiento por solución en el trámite (conciliación)': 'Conciliación',
    'No admisión por extemporaneidad y falta de materia': 'Improcedente (Incompetencia, Falta de elementos, No existe materia, Inadmisible, etc.)',
}
dict_hechos = {
    'Violación a los Derechos de las Personas Privadas de su Libertad': 'Derecho.de.las.Personas.Privadas.de.la.Libertad',
    'Otra violación al derecho a la seguridad jurídica y libertad personal': 'Derecho.a.la.Libertad.y.Seguridad.Personales** Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Transgresión del Derecho de Petición': 'Derecho.de.Petición',
    'Violación del Derecho a la Integridad y Seguridad Personales': 'Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Violación del Derecho a la Seguridad Jurídica': 'Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Discriminación': 'Derecho.a.la.Igualdad.y.No.Discriminción',
    'Tortura': 'Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Violación del Derecho a la Integridad y Seguridad Personales | Detención Arbitraria': 'Derecho.a.la.Integridad.y.Seguridad.Personal** Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Indeterminado': 'Otro',
    'Obstaculización, restricción o negativa al acceso a los servicios de salud': 'Derecho.a.la.Salud',
    'Violación del Derecho a la Integridad Física': 'Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Negligencia Médica': 'Derecho.a.la.Salud',
    'Violación del Derecho a la Protección de la Salud': 'Derecho.a.la.Salud',
    'Abuso de Autoridad': 'Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Prestación Indebida del Servicio Público': 'Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Negativa u omisión al acceso a actividades para la reinserción, como deporte, capacitación laboral y trabajo penitenciario': 'Derecho.a.la.Reinserción.Social',
    'Violación del Derecho al Trato Digno': 'Derecho.a.la.Igualdad.y.un.Trato.Digno',
    'Otra violación al derecho a la protección de la salud': 'Derecho.a.la.Salud',
    'Violación al Principio de Legalidad en el Desempeño de la Función Pública': 'Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Violación a los Derechos de las Personas Privadas de su Libertad | Tortura': 'Derecho.de.las.Personas.Privadas.de.la.Libertad** Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Violación del Derecho a la Vida': 'Derecho.a.la.Vida',
    'Tratos crueles, inhumanos o degradantes': 'Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Violación al Principio de Legalidad en el Desempeño de la Función Pública | Detención Arbitraria': 'Derecho.a.la.Legalidad.y.Seguridad.Jurídica** Derecho.a.la.Libertad.y.Seguridad.Personales',
    'Violación al Derecho a la Legalidad y Seguridad Jurídica': 'Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Otra violación al derecho a la integridad y seguridad personales': 'Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Violación del Derecho a la Salud': 'Derecho.a.la.Salud',
    'Otra Violación a los derechos de las personas privadas de su libertad': 'Derecho.de.las.Personas.Privadas.de.la.Libertad',
    'Violación al Derecho a la Seguridad e Integridad Personales': 'Derecho.a.la.Integridad.y.Seguridad.Personal',
    'Trato Indigno': 'Derecho.a.la.Igualdad.y.un.Trato.Digno',
    'Aplicación arbitraria del sistema penitenciario en establecimiento de reclusión o prisión': 'Derecho.de.las.Personas.Privadas.de.la.Libertad** Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Violación a los Derechos de las Personas Privadas de su Libertad | Violación del Derecho a la Seguridad Jurídica': 'Derecho.de.las.Personas.Privadas.de.la.Libertad** Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
}
df['Fila'] = np.arange(1, len(df) + 1)
df['Celda_Vacia'] = ''
df['Estado'] = 'Guanajuato'
df['Nombre_Centro'] = 'Procuraduría de los Derechos Humanos del Estado de Guanajuato'
# Quién presenta Mapping
df['Quien_Presenta'] = 'El agraviado (PPL)'
# Aplicar la lógica de Quien_Presenta usando q_ampliado
quien_presenta_list = []
for idx, row in df.iterrows():
    quien_presenta = determinar_quien_presenta(row, q_ampliado)
    quien_presenta_list.append(quien_presenta)
df['Quien_Presenta'] = quien_presenta_list
df.loc[df['Organismo emisor'].str.contains('poder judi', case=False, na=False, regex=True), 'Quien_Presenta'] = 'Organo jurisdiccional (juces, etc.)'
df.loc[df['Organismo emisor'].str.contains('defen', case=False, na=False, regex=True), 'Quien_Presenta'] = 'Representante Legal'
df.loc[df['Recepcion'].str.contains('ofic', case=False, na=False, regex=True), 'Quien_Presenta'] = 'Medios de comunicación (Nota periodistica, redes sociales, etc.)'
# Cómo interpuso Mapping
df['Como_Interpuso'] = df['Recepcion']
df['Como_Interpuso'] = df['Como_Interpuso'].map(dict_recepciones).fillna(df['Como_Interpuso'])
df.loc[df['Organismo emisor'] == 'CNDH', 'Como_Interpuso'] = 'Remisiones por OPDH'
df['Como_Interpuso'] = df.apply(
    lambda row: row['Como_Interpuso'] if row['Organismo emisor'] == 'CNDH' 
    else dict_recepciones.get(row['Como_Interpuso'], row['Como_Interpuso']), 
    axis=1
)
df.loc[df['Organismo emisor'].str.contains('Comisión', case=False, na=False,regex=True), 'Quien_Presenta'] = 'OPDH (de oficio,remisiones por OPDH, etc.)'
# Status Mapping
df['Status'] = df['Conclusión']
df['Status'] = df['Status'].replace({'En trámite': 'En Trámite (en investigación, en proyecto de resolución, etc.)'})
df['Status'] = df['Status'].replace({'No Admisión': 'Concluida'})
df['Status'] = df['Status'].replace({'Sobreseimiento': 'Concluida'})
df['Status'] = df['Status'].replace({'Recomendación': 'Concluida'})
df['Status'] = df['Status'].replace({'No Recomendación': 'Concluida'})

# Individual Mappings
df['Personas'] = df['Personas'].str.replace('Indivdual', 'Individual', regex=False)
df['DH'] = df['Hecho'].map(dict_hechos).fillna(df['Hecho'])
df['Centro_P'] = 'CEPRERESO '+df['LugarProcedencia']
df['Recomendacion'] = df['Conclusión'].apply(lambda x: 'Sí' if x == 'Recomendación' else 'No')
df['Causal']=df['Alias_Conclusión']
df['Causal'] = df['Causal'].map(dict_causal).fillna(df['Causal'])

df[['Fila', 'Celda_Vacia', 'Estado', 'Nombre_Centro', 'Expediente', 'FechaInicio', 'Personas', 'Quien_Presenta', 'Como_Interpuso',
    'DH', 'Status', 'Causal', 'Recomendacion', 'Centro_P']].to_excel('ppl_cndh.xlsx', index=False)

print("="*60)
print(f'Expedientes totales 2025: {df.shape[0]}')
df.to_excel(f'ppl.xlsx', index=False)
print("="*60)

'''
    'Violación a los Derechos de las Personas Privadas de su Libertad':'Derecho.de.las.Personas.Privadas.de.la.Libertad',
    'Otra violación al derecho a la seguridad jurídica y libertad personal':'Derecho.a.la.Libertad.y.Seguridad.Personales** Derecho.a.la.Legalidad.y.Seguridad.Jurídica',
    'Transgresión del Derecho de Petición':'',
    'Violación del Derecho a la Integridad y Seguridad Personales':'',
    'Violación del Derecho a la Seguridad Jurídica':'',
    'Discriminación':'',
    'Tortura':'',
    'Violación del Derecho a la Integridad y Seguridad Personales | Detención Arbitraria':'',
    'Indeterminado':'',
    'Obstaculización, restricción o negativa al acceso a los servicios de salud':'',
    'Violación del Derecho a la Integridad Física':'',
    'Negligencia Médica':'',
    'Violación del Derecho a la Protección de la Salud':'',
    'Abuso de Autoridad':'',
    'Prestación Indebida del Servicio Público':'',
    'Negativa u omisión al acceso a actividades para la reinserción, como deporte, capacitación laboral y trabajo penitenciario':'',
    'Violación del Derecho al Trato Digno':'',
    'Otra violación al derecho a la protección de la salud':'',
    'Violación al Principio de Legalidad en el Desempeño de la Función Pública':'',
    'Violación a los Derechos de las Personas Privadas de su Libertad | Tortura':'',
    'Violación del Derecho a la Vida':'',
    'Tratos crueles, inhumanos o degradantes':'',
    'Violación al Principio de Legalidad en el Desempeño de la Función Pública | Detención Arbitraria':'',
    'Violación al Derecho a la Legalidad y Seguridad Jurídica':'',
    'Otra violación al derecho a la integridad y seguridad personales':'',
    'Violación del Derecho a la Salud':'',
    'Otra Violación a los derechos de las personas privadas de su libertad':'',
    'Violación al Derecho a la Seguridad e Integridad Personales':'',
    'Trato Indigno':'',
    'Aplicación arbitraria del sistema penitenciario en establecimiento de reclusión o prisión':'',
    'Violación a los Derechos de las Personas Privadas de su Libertad | Violación del Derecho a la Seguridad Jurídica':'',
'''