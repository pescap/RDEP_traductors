#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
excel_to_xml.py - Conversor de Excel (.xls) a RDEP XML

Este script lee un archivo Excel con datos de empleados y genera
un archivo RDEP XML valido con el formato correcto.

Uso:
    python excel_to_xml.py <archivo_entrada.xls> <archivo_salida.xml>
"""

import sys
import xlrd
from xml.etree.ElementTree import Element, SubElement, tostring
from xml.dom import minidom
from rdep_utils import (
    obtener_todas_las_columnas,
    normalizar_nombre,
    corregir_estab,
    corregir_id_discap,
    corregir_residencia_trab,
    corregir_tipo_trabaj_discap,
    corregir_pais_residencia,
    corregir_enfcatastro,
    formatear_decimal,
    ORDEN_EMPLEADO,
    ORDEN_DAT_RET_REL_DEP,
    COLUMNAS_METADATOS,
    HOJA_METADATOS,
    HOJA_EMPLEADOS,
)


# Campos que son parte del elemento <empleado>
CAMPOS_EMPLEADO = set(ORDEN_EMPLEADO)

# Campos monetarios (decimales)
CAMPOS_DECIMALES = {
    'suelSal', 'sobSuelComRemu', 'partUtil', 'intGrabGen', 'impRentEmpl',
    'decimTer', 'decimCuar', 'fondoReserva', 'salarioDigno', 'otrosIngRenGrav',
    'ingGravConEsteEmpl', 'apoPerIess', 'aporPerIessConOtrosEmpls',
    'deducVivienda', 'deducSalud', 'deducEducartcult', 'deducAliement',
    'deducVestim', 'deduccionTurismo', 'exoDiscap', 'exoTerEd', 'basImp',
    'impRentCaus', 'rebajaGastosPersonales', 'impuestoRentaRebajaGastosPersonales',
    'valRetAsuOtrosEmpls', 'valImpAsuEsteEmpl', 'valRet',
}


def leer_metadatos(workbook):
    """
    Lee los metadatos de la hoja 'Datos Empleador'.
    Formato: encabezados en fila 0, valores en fila 1.

    Args:
        workbook: Libro de trabajo xlrd

    Returns:
        Diccionario con metadatos
    """
    metadatos = {
        'numRuc': '',
        'anio': '',
        'tipoEmpleador': 'PRIVADO_MIXTO',
        'enteSegSocial': 'IESS',
    }

    # Mapeo de nombres en Excel a nombres de campo XML
    mapeo = {nombre_excel: tag_xml for tag_xml, nombre_excel in COLUMNAS_METADATOS}

    try:
        hoja = workbook.sheet_by_name(HOJA_METADATOS)

        # Leer encabezados de fila 0
        encabezados = []
        for col in range(hoja.ncols):
            encabezados.append(str(hoja.cell_value(0, col)).strip())

        # Leer valores de fila 1
        if hoja.nrows > 1:
            for col, encabezado in enumerate(encabezados):
                if encabezado in mapeo:
                    campo = mapeo[encabezado]
                    valor = hoja.cell_value(1, col)
                    # Convertir numeros a string
                    if isinstance(valor, float):
                        valor = str(int(valor))
                    else:
                        valor = str(valor).strip()
                    metadatos[campo] = valor

    except xlrd.XLRDError:
        print(f"Advertencia: No se encontro la hoja '{HOJA_METADATOS}'. Usando valores por defecto.")

    return metadatos


def leer_empleados(workbook):
    """
    Lee los datos de empleados de la hoja 'Retenciones Trabajadores'.

    Args:
        workbook: Libro de trabajo xlrd

    Returns:
        Lista de diccionarios con datos de empleados
    """
    empleados = []
    columnas = obtener_todas_las_columnas()

    try:
        hoja = workbook.sheet_by_name(HOJA_EMPLEADOS)
    except xlrd.XLRDError:
        print(f"Error: No se encontro la hoja '{HOJA_EMPLEADOS}'.")
        return empleados

    # Crear mapeo de nombre Excel a tag XML
    nombre_a_tag = {nombre_excel: tag_xml for tag_xml, nombre_excel in columnas}

    # Leer encabezados de la primera fila
    encabezados = []
    for col in range(hoja.ncols):
        valor = str(hoja.cell_value(0, col)).strip()
        encabezados.append(valor)

    # Leer datos de cada fila
    for fila in range(1, hoja.nrows):
        datos = {}
        tiene_datos = False

        for col, encabezado in enumerate(encabezados):
            if encabezado in nombre_a_tag:
                tag_xml = nombre_a_tag[encabezado]
                valor = hoja.cell_value(fila, col)

                # Convertir valor segun el tipo de campo
                if isinstance(valor, float):
                    if tag_xml in CAMPOS_DECIMALES:
                        valor = formatear_decimal(valor)
                    else:
                        # Para campos enteros, quitar decimales
                        valor = str(int(valor))
                else:
                    valor = str(valor).strip()

                if valor:
                    tiene_datos = True

                datos[tag_xml] = valor

        if tiene_datos:
            empleados.append(datos)

    return empleados


def aplicar_correcciones(datos):
    """
    Aplica las correcciones necesarias a los datos de un empleado.

    Args:
        datos: Diccionario con datos del empleado

    Returns:
        Diccionario con datos corregidos
    """
    # Normalizar nombres
    if 'apellidoTrab' in datos:
        datos['apellidoTrab'] = normalizar_nombre(datos['apellidoTrab'])
    if 'nombreTrab' in datos:
        datos['nombreTrab'] = normalizar_nombre(datos['nombreTrab'])

    # Corregir campos especificos
    if 'estab' in datos:
        datos['estab'] = corregir_estab(datos['estab'])
    if 'idDiscap' in datos:
        datos['idDiscap'] = corregir_id_discap(datos['idDiscap'])
    if 'residenciaTrab' in datos:
        datos['residenciaTrab'] = corregir_residencia_trab(datos['residenciaTrab'])
    if 'tipoTrabajDiscap' in datos:
        datos['tipoTrabajDiscap'] = corregir_tipo_trabaj_discap(datos['tipoTrabajDiscap'])
    if 'paisResidencia' in datos:
        datos['paisResidencia'] = corregir_pais_residencia(datos['paisResidencia'])
    if 'enfcatastro' in datos:
        datos['enfcatastro'] = corregir_enfcatastro(datos['enfcatastro'])

    return datos


def crear_elemento_empleado(datos):
    """
    Crea el elemento <empleado> con sus subelementos.

    Args:
        datos: Diccionario con datos del empleado

    Returns:
        Elemento XML <empleado>
    """
    empleado = Element('empleado')

    for tag in ORDEN_EMPLEADO:
        valor = datos.get(tag, '')
        elem = SubElement(empleado, tag)
        elem.text = str(valor) if valor else ''

    return empleado


def crear_elemento_dat_ret_rel_dep(datos):
    """
    Crea el elemento <datRetRelDep> con todos sus subelementos.

    Args:
        datos: Diccionario con todos los datos

    Returns:
        Elemento XML <datRetRelDep>
    """
    dat_elem = Element('datRetRelDep')

    for tag in ORDEN_DAT_RET_REL_DEP:
        if tag == 'empleado':
            empleado = crear_elemento_empleado(datos)
            dat_elem.append(empleado)
        else:
            valor = datos.get(tag, '0')
            elem = SubElement(dat_elem, tag)
            elem.text = str(valor) if valor else '0'

    return dat_elem


def crear_xml(metadatos, empleados):
    """
    Crea el documento XML completo.

    Args:
        metadatos: Diccionario con metadatos
        empleados: Lista de diccionarios con datos de empleados

    Returns:
        Elemento raiz <rdep>
    """
    # Crear elemento raiz
    rdep = Element('rdep')

    # Agregar metadatos en orden correcto
    for tag in ['numRuc', 'anio', 'tipoEmpleador', 'enteSegSocial']:
        elem = SubElement(rdep, tag)
        elem.text = metadatos.get(tag, '')

    # Crear contenedor de empleados
    ret_rel_dep = SubElement(rdep, 'retRelDep')

    # Agregar cada empleado
    for datos in empleados:
        # Aplicar correcciones
        datos = aplicar_correcciones(datos)
        # Crear elemento
        dat_elem = crear_elemento_dat_ret_rel_dep(datos)
        ret_rel_dep.append(dat_elem)

    return rdep


def formatear_xml(root):
    """
    Formatea el XML con indentacion adecuada.

    Args:
        root: Elemento raiz

    Returns:
        String con XML formateado
    """
    # Convertir a string
    xml_string = tostring(root, encoding='unicode')

    # Parsear con minidom para formatear
    dom = minidom.parseString(xml_string)
    xml_formateado = dom.toprettyxml(indent='    ')

    # Limpiar lineas vacias
    lineas = xml_formateado.split('\n')
    lineas_limpias = []
    for linea in lineas:
        if linea.strip():
            lineas_limpias.append(linea)

    # Reemplazar declaracion XML
    if lineas_limpias and lineas_limpias[0].startswith('<?xml'):
        lineas_limpias[0] = '<?xml version="1.0" encoding="ISO-8859-1" standalone="yes"?>'

    return '\n'.join(lineas_limpias)


def excel_a_xml(archivo_entrada, archivo_salida):
    """
    Convierte un archivo Excel a RDEP XML.

    Args:
        archivo_entrada: Ruta del archivo Excel de entrada
        archivo_salida: Ruta del archivo XML de salida
    """
    print(f"Leyendo archivo Excel: {archivo_entrada}")

    # Abrir libro de trabajo
    workbook = xlrd.open_workbook(archivo_entrada)

    # Leer metadatos
    metadatos = leer_metadatos(workbook)
    print(f"  RUC: {metadatos.get('numRuc', 'N/A')}")
    print(f"  Ano: {metadatos.get('anio', 'N/A')}")

    # Leer empleados
    empleados = leer_empleados(workbook)
    print(f"Empleados encontrados: {len(empleados)}")

    if not empleados:
        print("Error: No se encontraron datos de empleados.")
        sys.exit(1)

    # Crear XML
    print("Generando XML...")
    root = crear_xml(metadatos, empleados)

    # Formatear y escribir
    xml_formateado = formatear_xml(root)

    print(f"Escribiendo archivo XML: {archivo_salida}")
    with open(archivo_salida, 'w', encoding='latin-1') as f:
        f.write(xml_formateado)

    print("Conversion completada exitosamente!")
    print(f"\nEl archivo XML contiene {len(empleados)} empleados.")


def main():
    """Funcion principal."""
    if len(sys.argv) < 3:
        print("Uso: python excel_to_xml.py <archivo_entrada.xls> <archivo_salida.xml>")
        print("\nEjemplo:")
        print("  python excel_to_xml.py empleados.xls RDEP_final.xml")
        sys.exit(1)

    archivo_entrada = sys.argv[1]
    archivo_salida = sys.argv[2]

    # Verificar extension del archivo de salida
    if not archivo_salida.endswith('.xml'):
        print("Advertencia: El archivo de salida deberia tener extension .xml")
        archivo_salida += '.xml'
        print(f"Se usara: {archivo_salida}")

    try:
        excel_a_xml(archivo_entrada, archivo_salida)
    except FileNotFoundError:
        print(f"Error: No se encontro el archivo '{archivo_entrada}'")
        sys.exit(1)
    except xlrd.XLRDError as e:
        print(f"Error al leer Excel: {e}")
        sys.exit(1)
    except ImportError:
        print("Error: No se encontro el modulo 'xlrd'.")
        print("Instale las dependencias con: pip install xlrd==1.2.0")
        sys.exit(1)
    except Exception as e:
        print(f"Error inesperado: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
