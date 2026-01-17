#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rdep_utils.py - Utilidades compartidas para herramientas RDEP

Este modulo contiene funciones y constantes compartidas entre los scripts
de correccion XML y conversion XML/Excel.
"""

import unicodedata
import re

# Orden correcto de elementos dentro de <empleado>
ORDEN_EMPLEADO = [
    'benGalpg',
    'enfcatastro',
    'numCargRebGastPers',
    'tipIdRet',
    'idRet',
    'apellidoTrab',
    'nombreTrab',
    'estab',
    'residenciaTrab',
    'paisResidencia',
    'aplicaConvenio',
    'tipoTrabajDiscap',
    'porcentajeDiscap',
    'tipIdDiscap',
    'idDiscap',
]

# Orden correcto de elementos dentro de <datRetRelDep>
ORDEN_DAT_RET_REL_DEP = [
    'empleado',
    'suelSal',
    'sobSuelComRemu',
    'partUtil',
    'intGrabGen',
    'impRentEmpl',
    'decimTer',
    'decimCuar',
    'fondoReserva',
    'salarioDigno',
    'otrosIngRenGrav',
    'ingGravConEsteEmpl',
    'sisSalNet',
    'apoPerIess',
    'aporPerIessConOtrosEmpls',
    'deducVivienda',
    'deducSalud',
    'deducEducartcult',
    'deducAliement',
    'deducVestim',
    'deduccionTurismo',
    'exoDiscap',
    'exoTerEd',
    'basImp',
    'impRentCaus',
    'rebajaGastosPersonales',
    'impuestoRentaRebajaGastosPersonales',
    'valRetAsuOtrosEmpls',
    'valImpAsuEsteEmpl',
    'valRet',
]

# Orden correcto de elementos en el header <rdep>
ORDEN_HEADER = [
    'numRuc',
    'anio',
    'tipoEmpleador',
    'enteSegSocial',
]

# Columnas para el archivo Excel (formato oficial SRI)
# Orden exacto segun el archivo de ejemplo del SRI
COLUMNAS_EXCEL = [
    ('benGalpg', 'Es beneficiario de Galápagos'),
    ('enfcatastro', 'Trabajador con o a cargo de personas con discapacidad, enfermedades catastróficas, raras y/o huérfanas'),
    ('numCargRebGastPers', 'Número de cargas familiares para rebaja de gastos personales'),
    ('tipIdRet', 'Tipo de identificación del trabajador'),
    ('idRet', 'Número de identificación del trabajador'),
    ('apellidoTrab', 'Apellidos del trabajador'),
    ('nombreTrab', 'Nombres del trabajador'),
    ('estab', 'Código del establecimiento'),
    ('residenciaTrab', 'Tipo de residencia'),
    ('paisResidencia', 'País de residencia'),
    ('aplicaConvenio', '¿Aplica convenio para evitar doble imposición?'),
    ('tipoTrabajDiscap', 'Condición del trabajador respecto a discapacidades'),
    ('porcentajeDiscap', 'Porcentaje de discapacidad'),
    ('tipIdDiscap', 'Tipo de identificación de la persona con discapacidad a quien sustituye o representa'),
    ('idDiscap', 'Número de identificación de la persona con discapacidad a quien sustituye o representa'),
    ('suelSal', 'Sueldos, salarios y otros ingresos gravados de impuesto a la renta (materia gravada de la seguridad social)'),
    ('sobSuelComRemu', 'Otros ingresos gravados de impuesto a la renta (materia no gravada de la seguridad social)'),
    ('partUtil', 'Participación de utilidades'),
    ('intGrabGen', 'Ingresos gravados generados con otros empleadores'),
    ('impRentEmpl', 'Impuesto a la Renta asumido por este empleador'),
    ('decimTer', 'Décimo tercer sueldo'),
    ('decimCuar', 'Décimo cuarto sueldo'),
    ('fondoReserva', 'Fondo de reserva'),
    ('salarioDigno', 'Compensación Económica Salario Digno'),
    ('otrosIngRenGrav', 'Otros ingresos en relación de dependencia que no constituyen materia gravada de impuesto a la renta'),
    ('ingGravConEsteEmpl', 'Ingresos gravados con el empleador'),
    ('sisSalNet', 'Tipo sistema salario neto'),
    ('apoPerIess', 'Aporte personal a la seguridad social con este empleador (únicamente pagado por el trabajador), aportes personales a las cajas Militar o Policial para fines de retiro o cesantía'),
    ('aporPerIessConOtrosEmpls', 'Aporte personal a la seguridad social con otros empleadores (únicamente pagado por el trabajador)'),
    ('deducVivienda', 'Gastos personales por vivienda'),
    ('deducSalud', 'Gastos personales por salud'),
    ('deducEducartcult', 'Gastos personales por educación arte y cultura'),
    ('deducAliement', 'Gastos personales por alimentación'),
    ('deducVestim', 'Gastos personales por vestimenta'),
    ('deduccionTurismo', 'Gastos personales por turismo'),
    ('exoDiscap', 'Exoneración por discapacidad'),
    ('exoTerEd', 'Exoneración por tercera edad'),
    ('basImp', 'Base imponible gravada'),
    ('impRentCaus', 'Impuesto a la Renta causado'),
    ('rebajaGastosPersonales', 'Rebaja por gastos personales'),
    ('impuestoRentaRebajaGastosPersonales', 'Impuesto a la renta despues de la rebaja de gastos personales'),
    ('valRetAsuOtrosEmpls', 'I. Renta retenido y asumido por otros empleadores'),
    ('valImpAsuEsteEmpl', 'I. Renta asumido por este empleador'),
    ('valRet', 'I. Renta retenido al trabajador'),
]

# Columnas de metadatos (hoja Datos Empleador)
COLUMNAS_METADATOS = [
    ('numRuc', 'RUC del empleador'),
    ('anio', 'Período fiscal'),
    ('tipoEmpleador', 'Tipo empleador'),
    ('enteSegSocial', 'Ente seguridad social'),
]

# Nombres de hojas segun formato oficial
HOJA_METADATOS = 'Datos Empleador'
HOJA_EMPLEADOS = 'Retenciones Trabajadores'


def quitar_tildes(texto):
    """
    Remueve tildes y acentos de un texto.

    Args:
        texto: String con posibles tildes

    Returns:
        String sin tildes
    """
    if not texto:
        return texto

    # Mapeo directo de caracteres acentuados (para ISO-8859-1 y UTF-8)
    reemplazos = {
        # Minusculas
        'á': 'a', 'à': 'a', 'ä': 'a', 'â': 'a', 'ã': 'a',
        'é': 'e', 'è': 'e', 'ë': 'e', 'ê': 'e',
        'í': 'i', 'ì': 'i', 'ï': 'i', 'î': 'i',
        'ó': 'o', 'ò': 'o', 'ö': 'o', 'ô': 'o', 'õ': 'o',
        'ú': 'u', 'ù': 'u', 'ü': 'u', 'û': 'u',
        'ñ': 'n',
        'ç': 'c',
        # Mayusculas
        'Á': 'A', 'À': 'A', 'Ä': 'A', 'Â': 'A', 'Ã': 'A',
        'É': 'E', 'È': 'E', 'Ë': 'E', 'Ê': 'E',
        'Í': 'I', 'Ì': 'I', 'Ï': 'I', 'Î': 'I',
        'Ó': 'O', 'Ò': 'O', 'Ö': 'O', 'Ô': 'O', 'Õ': 'O',
        'Ú': 'U', 'Ù': 'U', 'Ü': 'U', 'Û': 'U',
        'Ñ': 'N',
        'Ç': 'C',
    }

    # Primero aplicar reemplazos directos
    resultado = texto
    for acentuado, sin_acento in reemplazos.items():
        resultado = resultado.replace(acentuado, sin_acento)

    # Luego aplicar normalizacion NFD para cualquier otro caracter
    try:
        texto_normalizado = unicodedata.normalize('NFD', resultado)
        resultado = ''.join(
            c for c in texto_normalizado
            if unicodedata.category(c) != 'Mn'
        )
    except Exception:
        pass  # Si falla la normalizacion, usar el resultado del reemplazo directo

    return resultado


def normalizar_nombre(texto):
    """
    Normaliza un nombre o apellido:
    - Convierte a mayusculas
    - Quita tildes
    - Elimina espacios multiples
    - Quita espacios al inicio y final

    Args:
        texto: Nombre o apellido a normalizar

    Returns:
        Nombre normalizado
    """
    if not texto:
        return texto
    # Quitar tildes
    texto = quitar_tildes(texto)
    # Convertir a mayusculas
    texto = texto.upper()
    # Eliminar espacios multiples
    texto = re.sub(r'\s+', ' ', texto)
    # Quitar espacios al inicio y final
    texto = texto.strip()
    return texto


def corregir_estab(estab):
    """
    Corrige el campo establecimiento a 3 digitos.

    Args:
        estab: Valor del establecimiento (puede ser '01', '1', '001', etc.)

    Returns:
        Establecimiento con 3 digitos (ej: '001')
    """
    if not estab:
        return '001'
    # Quitar espacios y convertir a string
    estab = str(estab).strip()
    # Rellenar con ceros a la izquierda
    return estab.zfill(3)


def corregir_id_discap(id_discap):
    """
    Corrige el campo idDiscap a 3 digitos.

    Args:
        id_discap: Valor del ID de discapacidad (puede ser '9999', '999', etc.)

    Returns:
        ID de discapacidad con 3 digitos (ej: '999')
    """
    if not id_discap:
        return '999'
    id_discap = str(id_discap).strip()
    # Si tiene 4 digitos y es 9999, convertir a 999
    if id_discap == '9999':
        return '999'
    # Si es un valor valido, asegurar 3 digitos
    if id_discap.isdigit():
        return id_discap[-3:].zfill(3)
    return id_discap


def corregir_residencia_trab(residencia):
    """
    Corrige el campo residenciaTrab.

    Args:
        residencia: Valor de residencia (puede ser 'None', '593', '01', '1', etc.)

    Returns:
        '01' para residencia en Ecuador (2 digitos)
    """
    if not residencia or str(residencia).strip() in ('', 'None', '593'):
        return '01'
    # Asegurar 2 digitos
    valor = str(residencia).strip()
    if valor.isdigit():
        return valor.zfill(2)
    return '01'


def corregir_tipo_trabaj_discap(tipo):
    """
    Corrige el campo tipoTrabajDiscap a 2 digitos.

    Args:
        tipo: Valor del tipo (puede ser '1', '01', '02', etc.)

    Returns:
        Tipo con 2 digitos (ej: '01')
    """
    if not tipo:
        return '01'
    valor = str(tipo).strip()
    if valor.isdigit():
        return valor.zfill(2)
    return valor


def corregir_pais_residencia(pais):
    """
    Corrige el campo paisResidencia.

    Args:
        pais: Valor del pais (puede estar vacio)

    Returns:
        '593' para Ecuador
    """
    if not pais or pais.strip() == '':
        return '593'
    return pais


def corregir_enfcatastro(valor):
    """
    Corrige el campo enfcatastro (enfermedad catastrofica).

    Args:
        valor: Valor actual ('01', '02', 'SI', 'NO', etc.)

    Returns:
        'SI' o 'NO'
    """
    if not valor:
        return 'NO'
    valor = str(valor).strip().upper()
    # Si ya es SI o NO, retornar
    if valor in ('SI', 'NO'):
        return valor
    # Convertir codigos numericos
    # 01 = NO, 02 = SI (asumiendo esta convencion)
    if valor == '01':
        return 'NO'
    if valor == '02':
        return 'SI'
    # Por defecto NO
    return 'NO'


def formatear_decimal(valor):
    """
    Formatea un valor decimal para XML.

    Args:
        valor: Valor numerico

    Returns:
        String con formato decimal (ej: '1234.56')
    """
    if valor is None:
        return '0'
    try:
        num = float(valor)
        # Si es entero, no mostrar decimales
        if num == int(num):
            return str(int(num))
        # Mostrar con 2 decimales
        return f'{num:.2f}'
    except (ValueError, TypeError):
        return str(valor)


def obtener_todas_las_columnas():
    """
    Retorna una lista ordenada de todas las columnas para Excel.

    Returns:
        Lista de tuplas (nombre_xml, nombre_excel)
    """
    return COLUMNAS_EXCEL


def obtener_nombres_columnas_excel():
    """
    Retorna solo los nombres de columnas para el encabezado Excel.

    Returns:
        Lista de nombres de columnas
    """
    return [col[1] for col in COLUMNAS_EXCEL]


def obtener_nombres_columnas_xml():
    """
    Retorna los nombres de campos XML en orden.

    Returns:
        Lista de nombres de campos XML
    """
    return [col[0] for col in COLUMNAS_EXCEL]
