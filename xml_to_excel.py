#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
xml_to_excel.py - Conversor de RDEP XML a Excel (.xls)

Este script extrae los datos de un archivo RDEP XML y los guarda
en un archivo Excel (.xls) editable.

Uso:
    python xml_to_excel.py <archivo_entrada.xml> <archivo_salida.xls>
"""

import sys
import xml.etree.ElementTree as ET
import xlwt
from rdep_utils import (
    obtener_todas_las_columnas,
    COLUMNAS_METADATOS,
    HOJA_METADATOS,
    HOJA_EMPLEADOS,
)


def extraer_datos_empleado(empleado_elem):
    """
    Extrae los datos de un elemento <empleado>.

    Args:
        empleado_elem: Elemento XML <empleado>

    Returns:
        Diccionario con los datos del empleado
    """
    datos = {}
    for child in empleado_elem:
        datos[child.tag] = child.text if child.text else ''
    return datos


def extraer_datos_dat_ret_rel_dep(dat_elem):
    """
    Extrae todos los datos de un elemento <datRetRelDep>.

    Args:
        dat_elem: Elemento XML <datRetRelDep>

    Returns:
        Diccionario con todos los datos (empleado + valores monetarios)
    """
    datos = {}

    # Extraer datos del empleado
    empleado = dat_elem.find('empleado')
    if empleado is not None:
        datos.update(extraer_datos_empleado(empleado))

    # Extraer otros campos (valores monetarios, etc.)
    for child in dat_elem:
        if child.tag != 'empleado':
            datos[child.tag] = child.text if child.text else ''

    return datos


def extraer_metadatos(root):
    """
    Extrae los metadatos del header del RDEP.

    Args:
        root: Elemento raiz <rdep>

    Returns:
        Diccionario con metadatos
    """
    metadatos = {}
    for tag in ['numRuc', 'anio', 'tipoEmpleador', 'enteSegSocial']:
        elem = root.find(tag)
        if elem is not None:
            metadatos[tag] = elem.text if elem.text else ''
        else:
            metadatos[tag] = ''
    return metadatos


def crear_excel(datos_empleados, metadatos, archivo_salida):
    """
    Crea un archivo Excel con los datos extraidos.
    Formato identico al archivo de ejemplo del SRI.

    Args:
        datos_empleados: Lista de diccionarios con datos de empleados
        metadatos: Diccionario con metadatos del RDEP
        archivo_salida: Ruta del archivo Excel de salida
    """
    # Crear libro de trabajo
    workbook = xlwt.Workbook(encoding='utf-8')

    # Crear hoja de metadatos (Datos Empleador)
    hoja_meta = workbook.add_sheet(HOJA_METADATOS)

    # Estilo para encabezados
    estilo_header = xlwt.XFStyle()
    font_header = xlwt.Font()
    font_header.bold = True
    estilo_header.font = font_header
    alignment_header = xlwt.Alignment()
    alignment_header.horz = xlwt.Alignment.HORZ_CENTER
    estilo_header.alignment = alignment_header

    # Estilo para datos
    estilo_dato = xlwt.XFStyle()
    alignment_dato = xlwt.Alignment()
    alignment_dato.horz = xlwt.Alignment.HORZ_LEFT
    estilo_dato.alignment = alignment_dato

    # Escribir metadatos en formato horizontal (como el ejemplo)
    # Fila 0: encabezados, Fila 1: valores
    for col, (tag, nombre_excel) in enumerate(COLUMNAS_METADATOS):
        hoja_meta.write(0, col, nombre_excel, estilo_header)
        valor = metadatos.get(tag, '')
        hoja_meta.write(1, col, valor, estilo_dato)
        # Ajustar ancho de columna
        hoja_meta.col(col).width = max(4000, len(nombre_excel) * 280)

    # Crear hoja de empleados (Retenciones Trabajadores)
    hoja_emp = workbook.add_sheet(HOJA_EMPLEADOS)

    # Obtener columnas
    columnas = obtener_todas_las_columnas()

    # Escribir encabezados
    for col, (tag_xml, nombre_excel) in enumerate(columnas):
        hoja_emp.write(0, col, nombre_excel, estilo_header)
        # Ajustar ancho de columna segun el nombre
        hoja_emp.col(col).width = max(3000, min(15000, len(nombre_excel) * 280))

    # Escribir datos de empleados
    for fila, datos in enumerate(datos_empleados, start=1):
        for col, (tag_xml, _) in enumerate(columnas):
            valor = datos.get(tag_xml, '')
            # Intentar convertir a numero si es posible
            try:
                if '.' in str(valor):
                    valor_num = float(valor)
                    hoja_emp.write(fila, col, valor_num, estilo_dato)
                elif valor.isdigit() and len(valor) < 10:
                    valor_num = int(valor)
                    hoja_emp.write(fila, col, valor_num, estilo_dato)
                else:
                    hoja_emp.write(fila, col, valor, estilo_dato)
            except (ValueError, AttributeError):
                hoja_emp.write(fila, col, valor, estilo_dato)

    # Guardar archivo
    workbook.save(archivo_salida)


def xml_a_excel(archivo_entrada, archivo_salida):
    """
    Convierte un archivo RDEP XML a Excel.

    Args:
        archivo_entrada: Ruta del archivo XML de entrada
        archivo_salida: Ruta del archivo Excel de salida
    """
    print(f"Leyendo archivo XML: {archivo_entrada}")

    # Parsear el archivo XML
    tree = ET.parse(archivo_entrada)
    root = tree.getroot()

    # Extraer metadatos
    metadatos = extraer_metadatos(root)
    print(f"  RUC: {metadatos.get('numRuc', 'N/A')}")
    print(f"  Ano: {metadatos.get('anio', 'N/A')}")

    # Extraer datos de empleados
    datos_empleados = []
    ret_rel_dep = root.find('retRelDep')

    if ret_rel_dep is not None:
        for dat_elem in ret_rel_dep.findall('datRetRelDep'):
            datos = extraer_datos_dat_ret_rel_dep(dat_elem)
            datos_empleados.append(datos)

    print(f"Empleados encontrados: {len(datos_empleados)}")

    # Crear archivo Excel
    print(f"Creando archivo Excel: {archivo_salida}")
    crear_excel(datos_empleados, metadatos, archivo_salida)

    print("Conversion completada exitosamente!")
    print(f"\nEl archivo contiene {len(datos_empleados)} empleados.")
    print("Hojas creadas:")
    print(f"  - {HOJA_METADATOS}: Informacion general del RDEP")
    print(f"  - {HOJA_EMPLEADOS}: Datos de todos los empleados")


def main():
    """Funcion principal."""
    if len(sys.argv) < 3:
        print("Uso: python xml_to_excel.py <archivo_entrada.xml> <archivo_salida.xls>")
        print("\nEjemplo:")
        print("  python xml_to_excel.py RDEP_2025.xml empleados.xls")
        sys.exit(1)

    archivo_entrada = sys.argv[1]
    archivo_salida = sys.argv[2]

    # Verificar extension del archivo de salida
    if not archivo_salida.endswith('.xls'):
        print("Advertencia: El archivo de salida deberia tener extension .xls")
        archivo_salida += '.xls'
        print(f"Se usara: {archivo_salida}")

    try:
        xml_a_excel(archivo_entrada, archivo_salida)
    except FileNotFoundError:
        print(f"Error: No se encontro el archivo '{archivo_entrada}'")
        sys.exit(1)
    except ET.ParseError as e:
        print(f"Error al parsear XML: {e}")
        sys.exit(1)
    except ImportError:
        print("Error: No se encontro el modulo 'xlwt'.")
        print("Instale las dependencias con: pip install xlwt")
        sys.exit(1)
    except Exception as e:
        print(f"Error inesperado: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
