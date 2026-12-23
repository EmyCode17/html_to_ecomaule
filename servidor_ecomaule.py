"""ECOMAULE: panel, recepción de biogás y recepción separada de costos SAP.
POST /api/costos valida y guarda la tabla; no publica información financiera.
La vista consolidada de costos se implementará después de validar la recepción.
Sin dependencias externas. BIOGAS_SYNC_KEY debe configurarse en Render.
El Excel de SharePoint sigue siendo la fuente maestra. Cada POST reemplaza
la fotografía completa; tras perder el disco temporal debe reenviarse la tabla.
"""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from zoneinfo import ZoneInfo
from collections import defaultdict
import hmac
import json
import os
import tempfile
import threading
import hashlib
import re
import unicodedata
from urllib.parse import urlsplit

RAIZ = Path(__file__).resolve().parent
HTML = RAIZ / 'ECOMAULE_Analytics_VINCULADO.html'
DATOS = Path(os.environ.get('BIOGAS_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-biogas.json')))
DATOS_COSTOS = Path(os.environ.get('COSTOS_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-costos.json')))
DATOS_INGRESOS = Path(os.environ.get('INGRESOS_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-ingresos.json')))
DATOS_ACOPIOS = Path(os.environ.get('ACOPIOS_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-acopios.json')))
DATOS_SEMANALES = Path(os.environ.get('COSTOS_SEMANALES_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-costos-semanales.json')))
LOCK = threading.Lock()
MAX_BODY = 5 * 1024 * 1024


def fecha(valor):
    texto = str(valor).strip()
    try:
        serial = Decimal(texto)
        if not serial.is_finite() or serial < 1 or serial > 80000:
            raise ValueError('Fecha serial fuera de rango')
        return (datetime(1899, 12, 30) + timedelta(days=float(serial))).date()
    except InvalidOperation:
        pass
    for formato in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y'):
        try:
            return datetime.strptime(texto[:10], formato).date()
        except ValueError:
            pass
    raise ValueError('Fecha no válida')


CAMPOS = {
    'Biogas Generado M3': 'GENERACION BIOGAS',
    'Toneladas tratadas': 'TON BIODIGESTION',
    'RILES tratados': 'RILES TRATADOS',
    'Lodos tratados': 'LODOS BIODIGESTION',
}


def hoy_chile():
    try:
        return datetime.now(ZoneInfo("America/Santiago")).date()
    except Exception as exc:
        raise ValueError("No se pudo obtener la zona America/Santiago; instala tzdata") from exc


def convertir(payload, corte=None):
    tabla = payload if isinstance(payload, list) else payload.get('value') if isinstance(payload, dict) else None
    if not isinstance(tabla, list) or not tabla or len(tabla) > 20000:
        raise ValueError('Se espera la lista completa de filas de PanelWebDAN (1 a 20000 filas)')
    corte = corte or hoy_chile()
    meses = defaultdict(Decimal)
    biogas_dias = defaultdict(set)
    futuras = 0
    dias = set()
    omitidas = 0
    presentes = set()
    for numero, fila in enumerate(tabla, 2):
        if not isinstance(fila, dict):
            raise ValueError(f'Fila {numero}: debe ser un objeto')
        valores = {nombre: fila.get(nombre) for nombre in CAMPOS
                   if fila.get(nombre) is not None and str(fila.get(nombre)).strip() != ''}
        if not valores:
            omitidas += 1
            continue
        try:
            dia = fecha(fila.get('Fecha', ''))
            if dia > corte:
                futuras += 1
                continue
            if dia in dias:
                raise ValueError(f'Fecha duplicada: {dia.isoformat()}')
            for nombre, raw in valores.items():
                texto = str(raw).strip().replace(' ', '').replace('\u00a0', '')
                if ',' in texto:
                    texto = texto.replace('.', '').replace(',', '.')
                try:
                    cantidad = Decimal(texto)
                except InvalidOperation as exc:
                    raise ValueError(f'{nombre}: valor no numérico') from exc
                if not cantidad.is_finite() or cantidad < 0 or cantidad > Decimal('1e12'):
                    raise ValueError(f'{nombre}: debe ser un número finito entre 0 y 1e12')
                meses[(dia.strftime('%Y-%m'), CAMPOS[nombre])] += cantidad
                presentes.add(nombre)
                if nombre == 'Biogas Generado M3':
                    biogas_dias[dia.strftime('%Y-%m')].add(dia)
        except (ValueError, InvalidOperation, OverflowError) as exc:
            raise ValueError(f'Fila {numero}: {exc}') from exc
        dias.add(dia)
    if not dias:
        raise ValueError('No hay filas con fecha e indicadores válidos; se conserva la carga anterior')
    ahora = datetime.now(timezone.utc).isoformat(timespec='seconds')
    avisos = [f'{omitidas} filas sin indicadores omitidas'] if omitidas else []
    avisos += [f'Sin valores recibidos: {nombre}' for nombre in CAMPOS if nombre not in presentes]
    resumen_promedio = {}
    for mes, fechas in sorted(biogas_dias.items()):
        fin = max(fechas)
        dias_periodo = fin.day
        faltantes = [f'{mes}-{d:02d}' for d in range(1, dias_periodo + 1)
                     if datetime(fin.year, fin.month, d).date() not in fechas]
        total = meses[(mes, 'GENERACION BIOGAS')]
        promedio = float(total / Decimal(dias_periodo)) if not faltantes else None
        resumen_promedio[mes] = {
            'corte': fin.isoformat(), 'dias': dias_periodo,
            'dias_con_datos': len(fechas), 'faltantes': faltantes,
            'total_m3': float(total), 'promedio_m3_dia': promedio,
        }
        if promedio is not None:
            meses[(mes, 'BIOGAS PROMEDIO DIARIO')] = Decimal(str(promedio))
        else:
            avisos.append(f'{mes}: promedio no disponible; faltan {len(faltantes)} días de biogás')
    if futuras:
        avisos.append(f'{futuras} filas futuras excluidas; corte máximo {corte.isoformat()}')
    return {
        'biogas_promedio_mensual': resumen_promedio,
        'fecha_corte_maxima': corte.isoformat(),
        '_filas_fuente': tabla,
        'registros': [{'periodo': mes, 'up': 'BIOGAS', 'cuenta': cuenta,
                       'escenario': 'REAL', 'valor': float(total), 'origen': 'SHAREPOINT_POWER_AUTOMATE'}
                      for (mes, cuenta), total in sorted(meses.items())],
        'archivo': 'Control de Operación DAN Ecomaule.xlsx · PanelWebDAN',
        'sincronizado': ahora, 'actualizado_archivo': 'No informado por Excel',
        'total': len(meses), 'meses': len({mes for mes, cuenta in meses}),
        'indicadores_recibidos': sorted(presentes), 'filas_diarias': len(dias),
        'advertencias': avisos, 'ultima_fecha': max(dias).isoformat(),
    }


def guardar(datos, destino=None):
    destino = destino or DATOS
    destino.parent.mkdir(parents=True, exist_ok=True)
    with LOCK:
        fd, nombre = tempfile.mkstemp(dir=destino.parent, prefix='ecomaule-', suffix='.tmp')
        try:
            with os.fdopen(fd, 'w', encoding='utf-8') as archivo:
                json.dump(datos, archivo, ensure_ascii=False, allow_nan=False)
                archivo.flush()
                os.fsync(archivo.fileno())
            os.replace(nombre, destino)
        finally:
            if os.path.exists(nombre):
                os.unlink(nombre)



COLUMNAS_COSTOS = (
    'Num OC', 'Fecha Creación OC', 'Descripción artículo/serv.',
    'Código de cliente/proveedor', 'Nombre de cliente/proveedor',
    'Total linea OC', 'Moneda del precio', 'Código de cuenta',
    'Nombre de cuenta', 'Ceco', 'Zona', 'Tipo Cliente',
    'Unidad Productiva', 'Equipos', 'Fecha Creacion EM',
    'Total Linea EM', 'Fecha de contabilización', 'Fecha Creacion FT',
    'Fecha Contabilización FT', 'Fecha de documento FT',
    'Fecha Vencimiento FT', 'Cancelado', 'Total Linea FT', 'Comentarios OC',
)
IMPORTES_COSTOS = ('Total linea OC', 'Total Linea EM', 'Total Linea FT')


def importe_costos(valor):
    if valor is None or str(valor).strip() == '':
        return None
    if isinstance(valor, bool):
        raise ValueError('No se admite un valor booleano como importe')
    texto = str(valor).strip().replace(' ', '').replace('\u00a0', '')
    con_simbolo = texto.startswith('$')
    if con_simbolo:
        texto = texto[1:]
    if ',' in texto:
        texto = texto.replace('.', '').replace(',', '.')
    elif con_simbolo and '.' in texto:
        partes = texto.split('.')
        if all(len(parte) == 3 and parte.isdigit() for parte in partes[1:]):
            texto = ''.join(partes)
    try:
        numero = Decimal(texto)
    except InvalidOperation as exc:
        raise ValueError('Importe no numérico') from exc
    if not numero.is_finite() or abs(numero) > Decimal('1e15'):
        raise ValueError('Importe fuera de rango')
    # Se conservan los decimales como texto exacto. No se mezclan monedas.
    return str(numero)


def convertir_costos(payload):
    tabla = payload if isinstance(payload, list) else payload.get('value') if isinstance(payload, dict) else None
    if not isinstance(tabla, list) or not 1 <= len(tabla) <= 20000:
        raise ValueError('Se espera la tabla completa de costos, entre 1 y 20000 filas')
    registros = []
    unidades = set()
    cuentas = set()
    huellas = set()
    duplicadas = sin_up = sin_importes = omitidas = canceladas = 0
    for numero, fila in enumerate(tabla, 2):
        if not isinstance(fila, dict):
            raise ValueError(f'Fila {numero}: debe ser un objeto')
        fila = {str(k).strip(): v for k, v in fila.items()}
        if not any(fila.get(k) is not None and str(fila.get(k)).strip() for k in COLUMNAS_COSTOS):
            omitidas += 1
            continue
        if not all(k in fila for k in ('Num OC', 'Código de cuenta', 'Unidad Productiva', *IMPORTES_COSTOS)):
            raise ValueError(f'Fila {numero}: faltan encabezados de la tabla de costos SAP')
        registro = {}
        for campo in COLUMNAS_COSTOS:
            valor = fila.get(campo)
            if isinstance(valor, (dict, list)):
                raise ValueError(f'Fila {numero}: {campo} debe ser un valor simple')
            if campo in IMPORTES_COSTOS:
                try:
                    registro[campo] = importe_costos(valor)
                except ValueError as exc:
                    raise ValueError(f'Fila {numero}, {campo}: {exc}') from exc
            else:
                registro[campo] = '' if valor is None else str(valor).strip()
        if not registro['Num OC'] or not registro['Código de cuenta']:
            raise ValueError(f'Fila {numero}: falta Num OC o Código de cuenta')
        unidad = registro['Unidad Productiva'].upper()
        # Mantener las denominaciones SAP originales: BIOGA no se cambia todavía.
        if unidad:
            unidades.add(unidad)
        else:
            sin_up += 1
        cuentas.add(registro['Código de cuenta'])
        if all(registro[k] is None for k in IMPORTES_COSTOS):
            sin_importes += 1
        if registro['Cancelado'].upper() in ('SI', 'SÍ', 'YES', 'Y'):
            canceladas += 1
        huella = hashlib.sha256(json.dumps(registro, sort_keys=True, ensure_ascii=False).encode('utf-8')).hexdigest()
        if huella in huellas:
            duplicadas += 1
        huellas.add(huella)
        registros.append(registro)
    if not registros:
        raise ValueError('No hay filas de costos válidas; se conserva la carga anterior')
    advertencias = [
        'Carga de recepción: todavía no se calculan costos consolidados.',
        'OC, EM y FT son etapas distintas y no deben sumarse entre sí.',
        'La base no incluye identificadores únicos completos de líneas EM/FT; revisar duplicados antes de consolidar.',
        'Las fechas se conservan como llegan de Excel; no se aplican períodos ni ajustes contables.',
        'Los importes no se convierten de moneda ni se asignan a UP distintas de las informadas.',
    ]
    for cantidad, mensaje in (
        (duplicadas, 'filas idénticas detectadas y conservadas para revisión'),
        (sin_up, 'filas sin UP, conservadas sin asignación'),
        (sin_importes, 'filas sin importes'),
        (omitidas, 'filas vacías omitidas'),
        (canceladas, 'filas marcadas canceladas, conservadas para revisión'),
    ):
        if cantidad:
            advertencias.append(f'{cantidad} {mensaje}')
    return {
        'tipo': 'COSTOS_SAP',
        'sincronizado': datetime.now(timezone.utc).isoformat(timespec='seconds'),
        'filas_recibidas': len(tabla), 'filas_guardadas': len(registros),
        'unidades_productivas': sorted(unidades), 'cuentas_contables': len(cuentas),
        'duplicadas_identicas': duplicadas, 'filas_sin_up': sin_up,
        'filas_canceladas': canceladas, 'advertencias': advertencias,
        'registros': registros,
    }



def encabezado_ingreso(valor):
    texto = re.sub(r'_x([0-9a-fA-F]{4})_', lambda m: chr(int(m[1], 16)), str(valor))
    texto = ''.join(c for c in unicodedata.normalize('NFD', texto) if not unicodedata.combining(c))
    return ' '.join(texto.upper().split())


def convertir_ingresos(payload):
    tabla = payload if isinstance(payload, list) else payload.get('value') if isinstance(payload, dict) else None
    if not isinstance(tabla, list) or not 1 <= len(tabla) <= 20000:
        raise ValueError('Se espera la tabla completa PaneldeIngresos (1 a 20000 filas)')
    ups = ('COMPOST', 'LODOS', 'BIOGAS', 'RELLENO', 'VAL ENV')
    requeridos = {'FECHA', 'RILES PPTO INGRESOS'}
    for up in ups:
        requeridos.update((f'{up} INGRESOS', f'{up} PPTO INGRESOS'))
        if up != 'VAL ENV':
            requeridos.update((f'{up} TON D', f'{up} TON PPTO'))
    dias = []
    vistos = set()
    vacias = 0
    for n, fila in enumerate(tabla, 2):
        if not isinstance(fila, dict):
            raise ValueError(f'Fila {n}: debe ser un objeto')
        normal = {}
        for k, v in fila.items():
            nombre = encabezado_ingreso(k)
            if nombre in normal:
                raise ValueError(f'Fila {n}: encabezado duplicado después de normalizar: {nombre}')
            normal[nombre] = v
        if not any(str(normal.get(k) or '').strip() for k in requeridos):
            vacias += 1
            continue
        faltan = requeridos - normal.keys()
        if faltan:
            raise ValueError('Faltan encabezados: ' + ', '.join(sorted(faltan)))
        try:
            dia = fecha(normal['FECHA']).isoformat()
        except (ValueError, OverflowError) as exc:
            raise ValueError(f'Fila {n}: fecha no válida') from exc
        if dia in vistos:
            raise ValueError(f'Fila {n}: fecha duplicada {dia}; se espera una fila por día')
        vistos.add(dia)
        valores = {}
        for campo in requeridos - {'FECHA'}:
            raw = normal[campo]
            if isinstance(raw, (list, dict, bool)):
                raise ValueError(f'Fila {n}, {campo}: valor no numérico')
            try:
                num = importe_costos(raw)
            except ValueError as exc:
                raise ValueError(f'Fila {n}, {campo}: {exc}') from exc
            valores[campo] = num
        for up in ups:
            def numero(campo):
                v = valores.get(campo)
                return None if v is None else float(Decimal(v))
            ppto = numero(f'{up} PPTO INGRESOS')
            if up == 'BIOGAS':
                riles = numero('RILES PPTO INGRESOS')
                ppto = None if ppto is None or riles is None else float(Decimal(valores['BIOGAS PPTO INGRESOS']) + Decimal(valores['RILES PPTO INGRESOS']))
            dias.append({'fecha': dia, 'up': up,
                         'ingreso_real': numero(f'{up} INGRESOS'), 'ingreso_ppto': ppto,
                         'ton_real': numero(f'{up} TON D'), 'ton_ppto': numero(f'{up} TON PPTO')})
    if not dias:
        raise ValueError('Sin datos válidos; se conserva la carga anterior')
    return {'sincronizado': datetime.now(timezone.utc).isoformat(timespec='seconds'),
            'filas_recibidas': len(tabla), 'dias_recibidos': len(vistos), 'filas_vacias': vacias,
            'registros': dias, 'advertencias': [
                'BIOGAS real ya incluye RILES; PPTO ingreso = BIOGAS + RILES.',
                'BIOGAS TON D = lodos y RILES de biodigestión. UP LODOS es independiente.',
                'BIOGAS TON PPTO se toma como viene de Excel; verificar que contemple ambos materiales.',
                'RILES no tiene desglose real separado en esta tabla.',
                'El corte limita fechas, pero no confirma que la carga del día esté completa.',
                'Verificar que el PPTO tenga cero en días no presupuestados; se suma cada fila recibida.',
                'VAL ENV no tiene toneladas informadas. Los vacíos se conservan como sin dato.',
            ]}


# Este módulo se incorpora al servidor completo, sin dependencias nuevas.
ACOPIOS_CAMPOS = {
    'Stock Acopio Sanitario': 'stock_sanitario',
    'Stock Acopio Orgánico': 'stock_organico',
    'Lodo Acopio Sanitario Tratado': 'acopio_sanitario_tratado',
    'Lodo Acopio Orgánico Tratado': 'acopio_organico_tratado',
    'Lodo Fresco Sanitario Tratado': 'fresco_sanitario_tratado',
    'Lodo Fresco Orgánico Tratado': 'fresco_organico_tratado',
    'Total Tratamiento': 'total_tratamiento',
    'Proyección Fresco': 'plan_fresco_organico',
    'Proyección Fresco Sanitario': 'plan_fresco_sanitario',
    'Proyección Acopio Orgánico': 'plan_acopio_organico',
    'Proyección Acopio Sanitario': 'plan_acopio_sanitario',
    'Proyección de Tratamiento': 'proyeccion_tratamiento',
    'Cancha Habilitada m2': 'cancha_m2',
    'Rendimiento ton/m2': 'rendimiento_t_m2',
    'Costo de Reforzamiento Monorelleno': 'costo_reforzamiento',
    'Traslado de lodo a RSU': 'costo_traslado',
    'Eliminación de los muros perimetrales': 'costo_muros',
    'Costos Maquinaria': 'costo_maquinaria',
    'Costos Combustible': 'costo_combustible',
    'Costo Viruta': 'costo_viruta',
}


def periodo_acopio(valor):
    texto = str(valor).strip().lower()
    if re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', texto):
        if not 2000 <= int(texto[:4]) <= 2199:
            raise ValueError('Año fuera de rango')
        return texto
    meses = {'ene': 1, 'jan': 1, 'feb': 2, 'mar': 3, 'abr': 4, 'apr': 4,
             'may': 5, 'jun': 6, 'jul': 7, 'ago': 8, 'aug': 8,
             'sep': 9, 'sept': 9, 'set': 9, 'oct': 10, 'nov': 11, 'dic': 12, 'dec': 12}
    m = re.fullmatch(r'([a-z]+)\.?\s*[-/ ]\s*(\d{2}|\d{4})', texto)
    if m and m[1] in meses:
        anio = int(m[2]) + (2000 if len(m[2]) == 2 else 0)
        if not 2000 <= anio <= 2199:
            raise ValueError('Año fuera de rango')
        return f'{anio:04d}-{meses[m[1]]:02d}'
    dia = fecha(valor)
    if not 2000 <= dia.year <= 2199:
        raise ValueError('Año fuera de rango')
    return dia.strftime('%Y-%m')


def numero_acopio(raw, campo):
    if isinstance(raw, (bool, list, dict)):
        raise ValueError('Se requiere un número o una celda vacía')
    if raw is None or str(raw).strip() == '':
        return None
    if isinstance(raw, str):
        texto = raw.strip().replace('\u00a0', '').replace(' ', '').replace('$', '')
        if texto in ('-', '–', '—'):
            return 0.0  # Guion contable explícito: cero; las celdas vacías siguen siendo None.
        if campo != 'rendimiento_t_m2' and re.fullmatch(r'[+-]?\d{1,3}(?:\.\d{3})+', texto):
            texto = texto.replace('.', '')
        raw = texto
    valor = importe_costos(raw)
    numero = Decimal(valor)
    if not campo.startswith('costo_') and numero < 0:
        raise ValueError('Stock, tratamiento, superficie y rendimiento no pueden ser negativos')
    return float(numero)


def convertir_acopios(payload):
    tabla = payload if isinstance(payload, list) else payload.get('value') if isinstance(payload, dict) else None
    if not isinstance(tabla, list) or not 1 <= len(tabla) <= 2400:
        raise ValueError('Se espera la tabla completa PlanAcopios (1 a 2400 meses)')
    registros = []
    vistos = set()
    omitidas = 0
    columnas_ausentes = set()
    avisos = []
    for n, fila in enumerate(tabla, 2):
        if not isinstance(fila, dict):
            raise ValueError(f'Fila {n}: debe ser un objeto')
        normal = {}
        for k, v in fila.items():
            clave = encabezado_ingreso(k)
            if clave in normal:
                raise ValueError(f'Fila {n}: encabezado duplicado {clave}')
            normal[clave] = v
        if 'PROYECCION FRESCO ORGANICO' in normal:
            normal['PROYECCION FRESCO'] = normal['PROYECCION FRESCO ORGANICO']
        if not any(normal.get(encabezado_ingreso(c)) is not None and str(normal.get(encabezado_ingreso(c))).strip()
                   for c in ('Fecha', *ACOPIOS_CAMPOS)):
            omitidas += 1
            continue
        if not {'FECHA', 'STOCK ACOPIO SANITARIO', 'STOCK ACOPIO ORGANICO'}.issubset(normal):
            raise ValueError(f'Fila {n}: se requieren Fecha, Stock Acopio Sanitario y Stock Acopio Orgánico')
        try:
            periodo = periodo_acopio(normal['FECHA'])
        except (ValueError, InvalidOperation, OverflowError) as exc:
            raise ValueError(f'Fila {n}: Fecha no válida (ejemplo: nov-26 o una fecha Excel)') from exc
        if periodo in vistos:
            raise ValueError(f'Fila {n}: mes duplicado {periodo}; se espera una fila mensual')
        vistos.add(periodo)
        registro = {'periodo': periodo}
        for columna, campo in ACOPIOS_CAMPOS.items():
            encabezado = encabezado_ingreso(columna)
            if encabezado not in normal:
                if not campo.startswith('costo_'):
                    columnas_ausentes.add(columna)
            try:
                registro[campo] = numero_acopio(normal.get(encabezado), campo)
            except (ValueError, InvalidOperation) as exc:
                raise ValueError(f'Fila {n}, {columna}: {exc}') from exc
        stocks = [registro['stock_sanitario'], registro['stock_organico']]
        registro['stock_total'] = sum(stocks) if all(v is not None for v in stocks) else None
        componentes = [registro[k] for k in ('acopio_sanitario_tratado', 'acopio_organico_tratado', 'fresco_sanitario_tratado', 'fresco_organico_tratado')]
        total = registro['total_tratamiento']
        if total is not None and all(v is not None for v in componentes) and abs(total - sum(componentes)) > 1:
            avisos.append(f'{periodo}: Total Tratamiento difiere de sus componentes; se conserva el total de Excel')
        costos = [registro[k] for k in ACOPIOS_CAMPOS.values() if k.startswith('costo_')]
        registro['costo_total'] = sum(costos) if all(v is not None for v in costos) else None
        registros.append(registro)
    if not registros or not any(any(r[k] is not None for k in ACOPIOS_CAMPOS.values()) for r in registros):
        raise ValueError('No hay valores de acopios; se conserva la carga anterior')
    avisos += [f'Sin columna: {columna}' for columna in sorted(columnas_ausentes)]
    return {
        'tipo': 'PLAN_ACOPIOS', 'tabla': 'PlanAcopios',
        'sincronizado': datetime.now(timezone.utc).isoformat(timespec='seconds'),
        'filas_recibidas': len(tabla), 'filas_omitidas': omitidas,
        'meses': len(registros), 'meses_con_stock': sum(r['stock_total'] is not None for r in registros),
        'registros': sorted(registros, key=lambda r: r['periodo']),
        'advertencias': avisos,
        'criterios': [
            'Volúmenes de tratamiento informados en m³.',
            'Stock mensual: se muestra tal como viene; no se suma entre meses ni se descuenta automáticamente el tratamiento.',
            'Las fechas futuras se conservan porque pueden contener planificación.',
            'Celda vacía = sin dato; cero o guion contable explícito = cero.',
            'Rendimiento se muestra como viene de Excel, sin recalcularlo ni redondearlo en origen.',
        ],
    }



DATOS_EERR = Path(os.environ.get('EERR_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-eerr.json')))
UN_EERR = {'RELLENO', 'BIOGAS', 'LODOS', 'COMPOST'}

DATOS_COGS = Path(os.environ.get('COGS_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-cogs.json')))

def convertir_eerr(payload, provisional=False):
    filas = payload.get('value') if isinstance(payload, dict) else payload
    if not isinstance(filas, list) or not filas:
        raise ValueError('Se requiere la tabla completa del EERR')
    estados, registros, vistos = {}, [], set()
    periodos = None
    cuentas = {}
    for n, fila in enumerate(filas, 2):
        if not isinstance(fila, dict):
            raise ValueError(f'Fila {n} inválida')
        row = {encabezado_ingreso(k): v for k,v in fila.items()}
        campos = {'UN', 'GRUPO', 'CODIGO CUENTA', 'NOMBRE DE CUENTA'}
        if not campos.issubset(row):
            raise ValueError('Faltan columnas de identificación del EERR')
        meses = {}
        for k,v in row.items():
            if k in campos or k.startswith('@') or k == 'ITEMINTERNALID':
                continue
            p = periodo_acopio(k)
            if p in meses:
                raise ValueError(f'Mes duplicado en fila {n}')
            meses[p] = v
        if not meses or (periodos is not None and periodos != set(meses)):
            raise ValueError('Revisa los encabezados mensuales')
        periodos = set(meses)
        unidad = encabezado_ingreso(row['UN']).removeprefix('ECOMAULE_')
        grupo = encabezado_ingreso(row['GRUPO'])
        if unidad == 'PLANTA' and grupo == 'VALIDACION':
            if estados:
                raise ValueError('Validación duplicada')
            estados = {p: encabezado_ingreso(v) for p,v in meses.items()}
            if any(v not in ('REAL','PPTO','PRELIMINAR','PROVISIONAL') for v in estados.values()):
                raise ValueError('Indica Real, Ppto o Preliminar en cada mes')
            continue
        if unidad not in UN_EERR:
            raise ValueError(f'Unidad desconocida en fila {n}')
        codigo = str(row['CODIGO CUENTA']).strip()
        nombre = str(row['NOMBRE DE CUENTA']).strip()
        clave = codigo if codigo != '0' else encabezado_ingreso(nombre)
        if (unidad, clave) in vistos:
            raise ValueError(f'Cuenta duplicada en {unidad}: {nombre}')
        vistos.add((unidad, clave))
        cuentas.setdefault(unidad, set()).add(clave)
        registros.append(dict(up=unidad, codigo=codigo, nombre=nombre, grupo=row['GRUPO'],
                              meses={p:numero_acopio(v,'costo_eerr') for p,v in meses.items()}))
    requeridas = {'50000000','61000000','62000000','63000000','64000000','70000000','74000000','TONELADAS'}
    if provisional:
        requeridas = {'61000000','62000000','63000000','70000000'}
        if not estados:
            estados = {p:'PRELIMINAR' for p in periodos}
        registros = [r for r in registros if r['codigo'] in requeridas]
    if not estados or any(not requeridas.issubset(cuentas.get(u,set())) for u in UN_EERR):
        raise ValueError('Se requiere Validación y las cuentas principales de las cuatro unidades')
    return dict(estados=estados, ultimo_real=max((p for p,v in estados.items() if v=='REAL'),default=None),
                registros=registros)


DATOS_UNIT = Path(os.environ.get('COSTOS_UNIT_DATA_FILE', str(Path(tempfile.gettempdir()) / 'ecomaule-costos-unit.json')))
RUTA_UNIT = '/api/costos-semanales-unit'

def convertir_costos_semanales(payload, unitarios=False):
    tabla = payload if isinstance(payload, list) else payload.get('value') if isinstance(payload, dict) else None
    if not isinstance(tabla, list) or not 1 <= len(tabla) <= 20000:
        raise ValueError('Se espera la tabla completa CostosSemanales (1 a 20000 filas)')
    requeridos = {'TIPOS DE COSTOS', 'AGRUPACION', 'CODIGO CUENTA', 'NOMBRE DE CUENTA', 'UP'}
    registros, vistos, meses, unidades = [], set(), set(), set()
    omitidas, negativos = 0, 0
    columnas_periodo = None
    for n, fila in enumerate(tabla, 2):
        if not isinstance(fila, dict):
            raise ValueError(f'Fila {n}: se requiere un objeto')
        normal = {}
        for k, valor in fila.items():
            nombre = encabezado_ingreso(k)
            if nombre in normal:
                raise ValueError(f'Fila {n}: encabezado duplicado {nombre}')
            normal[nombre] = valor
        if not any(normal.get(k) is not None and str(normal.get(k)).strip() for k in requeridos):
            omitidas += 1
            continue
        if not requeridos.issubset(normal):
            raise ValueError('Faltan encabezados: ' + ', '.join(sorted(requeridos - normal.keys())))
        tipo = str(normal['TIPOS DE COSTOS'] or '').strip().upper()
        if tipo not in ('CF', 'CV'):
            raise ValueError(f'Fila {n}: Tipos de Costos debe ser CF o CV')
        unidad = str(normal['UP'] or '').strip().upper()
        unidad = {'BIOGA': 'BIOGAS'}.get(unidad, unidad)
        if unidad not in ('LODOS', 'COMPOST', 'BIOGAS', 'RELLENO', 'PLANTA'):
            raise ValueError(f'Fila {n}: UP no reconocida: {unidad}')
        codigo = str(normal['CODIGO CUENTA'] or '').strip()
        if re.fullmatch(r'\d+\.0', codigo):
            codigo = codigo[:-2]
        if not re.fullmatch(r'\d{6,12}', codigo):
            raise ValueError(f'Fila {n}: Código cuenta no válido')
        if (unidad, codigo) in vistos:
            raise ValueError(f'Fila {n}: cuenta duplicada para {unidad}: {codigo}')
        vistos.add((unidad, codigo))
        grupo = str(normal['AGRUPACION'] or '').strip()
        nombre = str(normal['NOMBRE DE CUENTA'] or '').strip()
        if not grupo or not nombre:
            raise ValueError(f'Fila {n}: falta agrupación o nombre de cuenta')
        periodos = {}
        for encabezado, valor in normal.items():
            if encabezado in requeridos or encabezado.startswith('@') or encabezado == 'ITEMINTERNALID':
                continue
            try:
                periodo = periodo_acopio(encabezado)
            except (ValueError, InvalidOperation, OverflowError):
                # Metadatos de Excel ignorados, sin tomar columnas no mensuales como importes.
                continue
            if periodo in periodos:
                raise ValueError(f'Fila {n}: dos columnas representan el mismo mes {periodo}')
            periodos[periodo] = valor
        if not periodos:
            raise ValueError('No se encontraron columnas mensuales, por ejemplo nov-26 o 2026-11')
        if columnas_periodo is None:
            columnas_periodo = set(periodos)
        elif set(periodos) != columnas_periodo:
            raise ValueError(f'Fila {n}: las columnas mensuales no coinciden con las otras filas')
        for periodo, raw in periodos.items():
            try:
                if unitarios and isinstance(raw, str) and raw.strip() not in ('', '-', '–', '—'):
                    valor = float(importe_costos(raw))
                else:
                    valor = numero_acopio(raw, 'costo_semanal')
            except (ValueError, InvalidOperation) as exc:
                raise ValueError(f'Fila {n}, {periodo}: {exc}') from exc
            if valor is not None and valor < 0:
                negativos += 1
            registros.append({'periodo': periodo, 'up': unidad, 'codigo': codigo,
                              'nombre': nombre, 'grupo': grupo, 'tipo': tipo, 'valor': valor})
            meses.add(periodo)
        unidades.add(unidad)
    if not registros:
        raise ValueError('No hay filas válidas de CostosSemanales; se conserva la carga anterior')
    avisos = [
        'Costos reales preliminares: no constituyen EERR cerrado ni presupuesto.',
        'Consolidado planta = LODOS + COMPOST + BIOGAS + RELLENO. PLANTA informada se usa solo para conciliación.',
        'CF y CV siguen la clasificación de Excel; CV es un costo total, no una tarifa por tonelada.',
        'Se conservan los signos: en esta base se espera gasto positivo; negativos se consideran ajustes.',
        'Los ceros y guiones contables son cero; las celdas vacías son datos faltantes.',
        'La fecha de recepción indica cuándo se envió la tabla, no hasta qué día está completo cada mes.',
        'VAL ENV no está incluida. No se infieren GAV, depreciaciones ni EBITDA a partir de esta tabla.',
    ]
    faltantes = {'LODOS', 'COMPOST', 'BIOGAS', 'RELLENO'} - unidades
    if faltantes:
        avisos.append('UP faltantes para consolidar: ' + ', '.join(sorted(faltantes)))
    if negativos:
        avisos.append(f'{negativos} importes negativos conservados; verificar criterio de signos')
    orden = sorted(meses)
    primero = int(orden[0][:4]) * 12 + int(orden[0][5:])
    ultimo = int(orden[-1][:4]) * 12 + int(orden[-1][5:])
    if ultimo - primero + 1 != len(orden):
        avisos.append('Hay meses intermedios sin columna. No se rellenan con cero ni se interpolan.')
    if unitarios:
        avisos = ['Costos por tonelada informados en Excel.']
    return {'tipo': 'COSTOS_UNITARIOS' if unitarios else 'COSTOS_SEMANALES', 'escenario': 'REAL_PRELIMINAR',
            'sincronizado': datetime.now(timezone.utc).isoformat(timespec='seconds'),
            'filas_recibidas': len(tabla), 'filas_cuentas': len(vistos), 'filas_omitidas': omitidas,
            'meses': len(meses), 'periodos': orden, 'unidades': sorted(unidades),
            'registros': registros, 'advertencias': avisos}


class Handler(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.0'

    def enviar(self, contenido, estado=200, tipo='application/json; charset=utf-8'):
        blob = contenido if isinstance(contenido, bytes) else json.dumps(contenido, ensure_ascii=False, allow_nan=False).encode('utf-8')
        self.send_response(estado)
        self.send_header('Content-Type', tipo)
        self.send_header('Content-Length', str(len(blob)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.end_headers()
        self.wfile.write(blob)

    def do_GET(self):
        ruta = urlsplit(self.path).path
        if ruta in ('/api/eerr','/api/cogs'):
            archivo = DATOS_COGS if ruta == '/api/cogs' else DATOS_EERR
            try:
                with LOCK:
                    datos = json.loads(archivo.read_text(encoding='utf8'))
                datos['hoy_chile'] = hoy_chile().isoformat()
                return self.enviar(datos)
            except FileNotFoundError:
                return self.enviar({'error':'Esperando primera carga del EERR'}, 503)
            except (OSError, ValueError):
                return self.enviar({'error':'No se pudo leer el EERR'}, 503)
        if ruta == '/health':
            return self.enviar({'status': 'ok', 'receptor_configurado': bool(os.environ.get('BIOGAS_SYNC_KEY')), 'datos_disponibles': DATOS.is_file(), 'receptor_costos_disponible': True, 'costos_disponibles': DATOS_COSTOS.is_file(), 'receptor_acopios_disponible': True, 'acopios_disponibles': DATOS_ACOPIOS.is_file()})
        if ruta in ('/api/costos-semanales', RUTA_UNIT):
            try:
                with LOCK:
                    archivo = DATOS_UNIT if ruta == RUTA_UNIT else DATOS_SEMANALES
                    datos = json.loads(archivo.read_text(encoding='utf-8'))
                datos['hoy_chile'] = hoy_chile().isoformat()
                for r in datos['registros']:
                    if r['periodo'] > datos['hoy_chile'][:7]:
                        r['valor'] = None
                return self.enviar(datos)
            except FileNotFoundError:
                return self.enviar({'error': 'Esperando primer envío de CostosSemanales desde Power Automate'}, 503)
            except (OSError, ValueError):
                return self.enviar({'error': 'No se pudieron leer costos semanales; reejecuta el flujo'}, 503)
        if ruta == '/api/acopios':
            # Consulta pública del piloto. El envío sigue requiriendo la clave compartida.
            try:
                with LOCK:
                    datos = json.loads(DATOS_ACOPIOS.read_text(encoding='utf-8'))
                datos['hoy_chile'] = hoy_chile().isoformat()
                # Mantener los costos en el archivo interno durante la revisión.
                for registro in datos['registros']:
                    for campo in list(registro):
                        if campo.startswith('costo_'):
                            del registro[campo]
                datos['criterios'] = ['Estimación operacional. El cierre mensual determina el resultado final.']
                datos['advertencias'] = [a for a in datos['advertencias'] if not a.startswith('Sin columna:')]
                return self.enviar(datos)
            except FileNotFoundError:
                return self.enviar({'error': 'Esperando el primer envío de PlanAcopios desde Power Automate'}, 503)
            except (OSError, ValueError):
                return self.enviar({'error': 'No se pudo leer PlanAcopios; vuelve a ejecutar el flujo'}, 503)
        if ruta == '/api/ingresos':
            # Piloto público autorizado: consulta sin clave; POST conserva autenticación.
            try:
                with LOCK:
                    datos = json.loads(DATOS_INGRESOS.read_text(encoding='utf-8'))
                datos['hoy_chile'] = hoy_chile().isoformat()
                for registro in datos['registros']:
                    if registro['fecha'] > datos['hoy_chile']:
                        registro['ingreso_real'] = None
                        registro['ton_real'] = None
                return self.enviar(datos)
            except FileNotFoundError:
                return self.enviar({'error': 'Esperando primer envío de PaneldeIngresos'}, 503)
            except (OSError, ValueError):
                return self.enviar({'error': 'No se pudo leer ingresos; reejecuta el flujo'}, 503)
        if ruta == '/api/maestro':
            try:
                with LOCK:
                    datos = json.loads(DATOS.read_text(encoding='utf-8'))
                if '_filas_fuente' in datos:
                    sincronizado = datos['sincronizado']
                    datos = convertir(datos['_filas_fuente'])
                    datos['sincronizado'] = sincronizado
                datos.pop('_filas_fuente', None)
                return self.enviar(datos)
            except FileNotFoundError:
                return self.enviar({'error': 'Esperando el primer envío de Power Automate', 'registros': []}, 503)
            except (OSError, ValueError):
                return self.enviar({'error': 'No se pudo leer la última carga; vuelve a ejecutar el flujo'}, 503)
        if ruta in ('/', '/' + HTML.name):
            try:
                return self.enviar(HTML.read_bytes(), tipo='text/html; charset=utf-8')
            except OSError:
                return self.enviar({'error': 'Falta el archivo HTML del panel'}, 503)
        return self.enviar({'error': 'Ruta no disponible'}, 404)

    def do_POST(self):
        ruta = urlsplit(self.path).path
        destinos = {
            '/api/biogas': (convertir, DATOS),
            '/api/costos': (convertir_costos, DATOS_COSTOS),
            '/api/ingresos': (convertir_ingresos, DATOS_INGRESOS),
            '/api/acopios': (convertir_acopios, DATOS_ACOPIOS),
            '/api/costos-semanales': (convertir_costos_semanales, DATOS_SEMANALES),
            RUTA_UNIT: (lambda filas: convertir_costos_semanales(filas, unitarios=True), DATOS_UNIT),
            '/api/eerr': (convertir_eerr, DATOS_EERR),
            '/api/cogs': (lambda filas: convertir_eerr(filas, provisional=True), DATOS_COGS),
        }
        if ruta not in destinos:
            return self.enviar({'error': 'Ruta no disponible'}, 404)
        clave = os.environ.get('BIOGAS_SYNC_KEY', '')
        if len(clave) < 32:
            return self.enviar({'error': 'Configura BIOGAS_SYNC_KEY con al menos 32 caracteres en Render'}, 503)
        recibido = self.headers.get('X-ECOMAULE-Key', '')
        if not hmac.compare_digest(recibido.encode('utf-8'), clave.encode('utf-8')):
            return self.enviar({'error': 'Clave de envío incorrecta'}, 401)
        if self.headers.get('Content-Type', '').split(';')[0].strip().lower() != 'application/json':
            return self.enviar({'error': 'Se requiere Content-Type: application/json'}, 415)
        try:
            tamano = int(self.headers.get('Content-Length', '0'))
            if not 0 < tamano <= MAX_BODY:
                return self.enviar({'error': 'Tamaño del envío no permitido'}, 413)
            self.connection.settimeout(30)
            payload = json.loads(self.rfile.read(tamano))
            procesar, destino = destinos[ruta]
            datos = procesar(payload)
        except (ValueError, UnicodeError, TimeoutError, OSError) as exc:
            return self.enviar({'error': str(exc)}, 400)
        try:
            guardar(datos, destino)
        except OSError:
            return self.enviar({'error': 'No se pudo guardar la carga; se debe reintentar'}, 500)
        if ruta in ('/api/costos', '/api/ingresos', '/api/acopios', '/api/costos-semanales', '/api/eerr', '/api/cogs', RUTA_UNIT):
            return self.enviar({'ok': True, **{k: v for k, v in datos.items() if k != 'registros'}})
        return self.enviar({'ok': True, 'meses': datos['meses'], 'registros': datos['total'], 'indicadores': datos['indicadores_recibidos'], 'filas_diarias': datos['filas_diarias'], 'sincronizado': datos['sincronizado']})


if __name__ == '__main__':
    puerto = int(os.environ.get('PORT', '10000'))
    print(f'ECOMAULE listo en puerto {puerto}', flush=True)
    with ThreadingHTTPServer(('0.0.0.0', puerto), Handler) as servidor:
        servidor.serve_forever()
