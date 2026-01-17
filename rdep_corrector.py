#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rdep_corrector.py - Corrector de archivos RDEP XML

Este script corrige automaticamente los errores comunes en archivos RDEP XML
generados por la plataforma, incluyendo:
- Normalizacion de nombres (mayusculas, sin tildes)
- Correccion de campos con valores incorrectos
- Reordenamiento de elementos XML
- Adicion de metadatos faltantes

Uso:
    python rdep_corrector.py <archivo_entrada.xml> <archivo_salida.xml>
"""

import sys
import xml.etree.ElementTree as ET
from xml.dom import minidom
from rdep_utils import (
    normalizar_nombre,
    corregir_estab,
    corregir_id_discap,
    corregir_residencia_trab,
    corregir_tipo_trabaj_discap,
    corregir_pais_residencia,
    corregir_enfcatastro,
    ORDEN_EMPLEADO,
    ORDEN_DAT_RET_REL_DEP,
    ORDEN_HEADER,
)


def corregir_empleado(empleado_elem):
    """
    Corrige todos los campos dentro del elemento <empleado>.

    Args:
        empleado_elem: Elemento XML <empleado>

    Returns:
        Elemento corregido
    """
    # Corregir apellidoTrab
    apellido = empleado_elem.find('apellidoTrab')
    if apellido is not None and apellido.text:
        apellido.text = normalizar_nombre(apellido.text)

    # Corregir nombreTrab
    nombre = empleado_elem.find('nombreTrab')
    if nombre is not None and nombre.text:
        nombre.text = normalizar_nombre(nombre.text)

    # Corregir estab (establecimiento)
    estab = empleado_elem.find('estab')
    if estab is not None:
        estab.text = corregir_estab(estab.text)

    # Corregir idDiscap
    id_discap = empleado_elem.find('idDiscap')
    if id_discap is not None:
        id_discap.text = corregir_id_discap(id_discap.text)

    # Corregir residenciaTrab
    residencia = empleado_elem.find('residenciaTrab')
    if residencia is not None:
        residencia.text = corregir_residencia_trab(residencia.text)

    # Corregir tipoTrabajDiscap
    tipo_trabaj = empleado_elem.find('tipoTrabajDiscap')
    if tipo_trabaj is not None:
        tipo_trabaj.text = corregir_tipo_trabaj_discap(tipo_trabaj.text)

    # Corregir paisResidencia
    pais = empleado_elem.find('paisResidencia')
    if pais is not None:
        pais.text = corregir_pais_residencia(pais.text)

    # Corregir enfcatastro
    enfcatastro = empleado_elem.find('enfcatastro')
    if enfcatastro is not None:
        enfcatastro.text = corregir_enfcatastro(enfcatastro.text)

    return empleado_elem


def ordenar_elementos_empleado(empleado_elem):
    """
    Reordena los elementos dentro de <empleado> segun el orden correcto.

    Args:
        empleado_elem: Elemento XML <empleado>

    Returns:
        Nuevo elemento con elementos ordenados
    """
    # Crear un diccionario con los elementos existentes
    elementos = {}
    for child in empleado_elem:
        elementos[child.tag] = child

    # Limpiar el elemento original
    empleado_elem.clear()

    # Agregar elementos en el orden correcto
    for tag in ORDEN_EMPLEADO:
        if tag in elementos:
            empleado_elem.append(elementos[tag])

    # Agregar cualquier elemento que no este en el orden (por si acaso)
    for tag, elem in elementos.items():
        if tag not in ORDEN_EMPLEADO:
            empleado_elem.append(elem)

    return empleado_elem


def ordenar_elementos_dat_ret_rel_dep(dat_elem):
    """
    Reordena los elementos dentro de <datRetRelDep> segun el orden correcto.

    Args:
        dat_elem: Elemento XML <datRetRelDep>

    Returns:
        Nuevo elemento con elementos ordenados
    """
    # Crear un diccionario con los elementos existentes
    elementos = {}
    for child in dat_elem:
        elementos[child.tag] = child

    # Limpiar el elemento original
    dat_elem.clear()

    # Agregar elementos en el orden correcto
    for tag in ORDEN_DAT_RET_REL_DEP:
        if tag in elementos:
            dat_elem.append(elementos[tag])

    # Agregar cualquier elemento que no este en el orden (por si acaso)
    for tag, elem in elementos.items():
        if tag not in ORDEN_DAT_RET_REL_DEP:
            dat_elem.append(elem)

    return dat_elem


def agregar_metadatos_faltantes(rdep_elem):
    """
    Agrega metadatos faltantes al elemento <rdep>.

    Args:
        rdep_elem: Elemento raiz <rdep>

    Returns:
        Elemento con metadatos completos
    """
    # Verificar si existe enteSegSocial
    ente_seg_social = rdep_elem.find('enteSegSocial')
    if ente_seg_social is None:
        # Crear el elemento
        ente_seg_social = ET.Element('enteSegSocial')
        ente_seg_social.text = 'IESS'

        # Encontrar la posicion correcta (despues de tipoEmpleador)
        tipo_empleador = rdep_elem.find('tipoEmpleador')
        if tipo_empleador is not None:
            idx = list(rdep_elem).index(tipo_empleador)
            rdep_elem.insert(idx + 1, ente_seg_social)
        else:
            # Si no hay tipoEmpleador, insertar al inicio
            rdep_elem.insert(0, ente_seg_social)

    return rdep_elem


def reordenar_header(rdep_elem):
    """
    Reordena los elementos del header <rdep> segun el orden correcto.

    Args:
        rdep_elem: Elemento raiz <rdep>

    Returns:
        Elemento con header reordenado
    """
    # Obtener elementos del header y retRelDep
    header_elementos = {}
    ret_rel_dep = None

    for child in list(rdep_elem):
        if child.tag == 'retRelDep':
            ret_rel_dep = child
            rdep_elem.remove(child)
        elif child.tag in ORDEN_HEADER:
            header_elementos[child.tag] = child
            rdep_elem.remove(child)
        # Otros elementos se mantienen

    # Reinsertar elementos del header en orden correcto
    for i, tag in enumerate(ORDEN_HEADER):
        if tag in header_elementos:
            rdep_elem.insert(i, header_elementos[tag])
        elif tag == 'enteSegSocial':
            # Crear si no existe
            elem = ET.Element(tag)
            elem.text = 'IESS'
            rdep_elem.insert(i, elem)

    # Reinsertar retRelDep al final
    if ret_rel_dep is not None:
        rdep_elem.append(ret_rel_dep)

    return rdep_elem


def procesar_rdep(archivo_entrada, archivo_salida):
    """
    Procesa un archivo RDEP XML y genera una version corregida.

    Args:
        archivo_entrada: Ruta del archivo XML de entrada
        archivo_salida: Ruta del archivo XML de salida
    """
    print(f"Leyendo archivo: {archivo_entrada}")

    # Intentar leer con UTF-8 primero (algunos archivos dicen ISO-8859-1 pero son UTF-8)
    contenido = None
    for encoding in ['utf-8', 'latin-1']:
        try:
            with open(archivo_entrada, 'r', encoding=encoding) as f:
                contenido = f.read()
            # Verificar que se puede parsear
            ET.fromstring(contenido)
            print(f"  Codificacion detectada: {encoding}")
            break
        except (UnicodeDecodeError, ET.ParseError):
            continue

    if contenido is None:
        raise ValueError("No se pudo leer el archivo con ninguna codificacion soportada")

    # Parsear el contenido XML
    root = ET.fromstring(contenido)

    # Reordenar header y agregar metadatos faltantes
    print("Corrigiendo header y metadatos...")
    reordenar_header(root)

    # Procesar cada empleado
    ret_rel_dep = root.find('retRelDep')
    if ret_rel_dep is not None:
        # Detectar y eliminar duplicados (mantener ultimo)
        empleados_por_id = {}
        duplicados = []

        for dat_elem in ret_rel_dep.findall('datRetRelDep'):
            empleado = dat_elem.find('empleado')
            if empleado is not None:
                id_ret = empleado.find('idRet')
                if id_ret is not None and id_ret.text:
                    id_valor = id_ret.text.strip()
                    if id_valor in empleados_por_id:
                        # Duplicado encontrado - el anterior sera eliminado
                        duplicados.append(id_valor)
                        # Eliminar el anterior
                        ret_rel_dep.remove(empleados_por_id[id_valor])
                    empleados_por_id[id_valor] = dat_elem

        # Mostrar duplicados encontrados
        if duplicados:
            print(f"\n*** DUPLICADOS DETECTADOS: {len(duplicados)} ***")
            for id_dup in duplicados:
                print(f"  - ID {id_dup}: se mantiene el ultimo registro")
            print()

        empleados_procesados = 0
        for dat_elem in ret_rel_dep.findall('datRetRelDep'):
            # Corregir y reordenar empleado
            empleado = dat_elem.find('empleado')
            if empleado is not None:
                corregir_empleado(empleado)
                ordenar_elementos_empleado(empleado)

            # Reordenar elementos de datRetRelDep
            ordenar_elementos_dat_ret_rel_dep(dat_elem)
            empleados_procesados += 1

        print(f"Empleados procesados: {empleados_procesados}")

    # Generar XML formateado
    print(f"Escribiendo archivo corregido: {archivo_salida}")

    # Convertir a string con formato
    xml_string = ET.tostring(root, encoding='unicode')

    # Parsear con minidom para formatear
    dom = minidom.parseString(xml_string)
    xml_formateado = dom.toprettyxml(indent='    ', encoding=None)

    # Limpiar lineas vacias extras que agrega minidom
    lineas = xml_formateado.split('\n')
    lineas_limpias = []
    for linea in lineas:
        # Saltar lineas que solo tienen espacios
        if linea.strip():
            lineas_limpias.append(linea)

    # Reemplazar la declaracion XML
    if lineas_limpias and lineas_limpias[0].startswith('<?xml'):
        lineas_limpias[0] = '<?xml version="1.0" encoding="ISO-8859-1" standalone="yes"?>'

    xml_final = '\n'.join(lineas_limpias)

    # Escribir archivo
    with open(archivo_salida, 'w', encoding='latin-1') as f:
        f.write(xml_final)

    print("Correccion completada exitosamente!")


def main():
    """Funcion principal."""
    if len(sys.argv) < 3:
        print("Uso: python rdep_corrector.py <archivo_entrada.xml> <archivo_salida.xml>")
        print("\nEjemplo:")
        print("  python rdep_corrector.py RDEP_2025.xml RDEP_2025_corregido.xml")
        sys.exit(1)

    archivo_entrada = sys.argv[1]
    archivo_salida = sys.argv[2]

    try:
        procesar_rdep(archivo_entrada, archivo_salida)
    except FileNotFoundError:
        print(f"Error: No se encontro el archivo '{archivo_entrada}'")
        sys.exit(1)
    except ET.ParseError as e:
        print(f"Error al parsear XML: {e}")
        sys.exit(1)
    except Exception as e:
        print(f"Error inesperado: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
