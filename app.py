#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RDEP Tools - Aplicacion web para corregir y convertir archivos RDEP

Uso local:
    streamlit run app.py

Despliegue:
    Conectar repo a Streamlit Cloud (https://share.streamlit.io)
"""

import streamlit as st
import xml.etree.ElementTree as ET
from io import BytesIO
import xlwt

# Importar utilidades locales
from rdep_utils import (
    obtener_todas_las_columnas,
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
    COLUMNAS_METADATOS,
    HOJA_METADATOS,
    HOJA_EMPLEADOS,
)


# ============================================================================
# AUTENTICACION SIMPLE
# ============================================================================

def check_password():
    """Verifica credenciales del usuario."""

    def password_entered():
        """Callback cuando se ingresa la contrasena."""
        if (st.session_state["username"] == st.secrets["credentials"]["username"] and
            st.session_state["password"] == st.secrets["credentials"]["password"]):
            st.session_state["authenticated"] = True
            del st.session_state["password"]
            del st.session_state["username"]
        else:
            st.session_state["authenticated"] = False

    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = None

    if st.session_state["authenticated"] is None:
        st.text_input("Usuario", key="username")
        st.text_input("Contrasena", type="password", key="password")
        st.button("Ingresar", on_click=password_entered)
        return False

    elif st.session_state["authenticated"] is False:
        st.text_input("Usuario", key="username")
        st.text_input("Contrasena", type="password", key="password")
        st.button("Ingresar", on_click=password_entered)
        st.error("Usuario o contrasena incorrectos")
        return False

    return True


# ============================================================================
# FUNCIONES DE CORRECCION XML (desde rdep_corrector.py)
# ============================================================================

def corregir_empleado(empleado_elem):
    """Corrige todos los campos dentro del elemento <empleado>."""
    campos_correccion = {
        'apellidoTrab': lambda x: normalizar_nombre(x) if x else x,
        'nombreTrab': lambda x: normalizar_nombre(x) if x else x,
        'estab': corregir_estab,
        'idDiscap': corregir_id_discap,
        'residenciaTrab': corregir_residencia_trab,
        'tipoTrabajDiscap': corregir_tipo_trabaj_discap,
        'paisResidencia': corregir_pais_residencia,
        'enfcatastro': corregir_enfcatastro,
    }

    for campo, funcion in campos_correccion.items():
        elem = empleado_elem.find(campo)
        if elem is not None:
            elem.text = funcion(elem.text)

    return empleado_elem


def ordenar_elementos(parent_elem, orden):
    """Reordena los elementos hijos segun el orden especificado."""
    elementos = {child.tag: child for child in parent_elem}
    parent_elem.clear()

    for tag in orden:
        if tag in elementos:
            parent_elem.append(elementos[tag])

    # Agregar elementos no listados
    for tag, elem in elementos.items():
        if tag not in orden:
            parent_elem.append(elem)

    return parent_elem


def reordenar_header(rdep_elem):
    """Reordena los elementos del header y agrega enteSegSocial si falta."""
    header_elementos = {}
    ret_rel_dep = None

    for child in list(rdep_elem):
        if child.tag == 'retRelDep':
            ret_rel_dep = child
            rdep_elem.remove(child)
        elif child.tag in ORDEN_HEADER:
            header_elementos[child.tag] = child
            rdep_elem.remove(child)

    for i, tag in enumerate(ORDEN_HEADER):
        if tag in header_elementos:
            rdep_elem.insert(i, header_elementos[tag])
        elif tag == 'enteSegSocial':
            elem = ET.Element(tag)
            elem.text = 'IESS'
            rdep_elem.insert(i, elem)

    if ret_rel_dep is not None:
        rdep_elem.append(ret_rel_dep)

    return rdep_elem


def procesar_xml(contenido_xml):
    """Procesa y corrige el contenido XML."""
    root = ET.fromstring(contenido_xml)

    # Reordenar header
    reordenar_header(root)

    # Procesar empleados
    ret_rel_dep = root.find('retRelDep')
    duplicados = []
    empleados_procesados = 0

    if ret_rel_dep is not None:
        # Detectar y eliminar duplicados
        empleados_por_id = {}

        for dat_elem in ret_rel_dep.findall('datRetRelDep'):
            empleado = dat_elem.find('empleado')
            if empleado is not None:
                id_ret = empleado.find('idRet')
                if id_ret is not None and id_ret.text:
                    id_valor = id_ret.text.strip()
                    if id_valor in empleados_por_id:
                        duplicados.append(id_valor)
                        ret_rel_dep.remove(empleados_por_id[id_valor])
                    empleados_por_id[id_valor] = dat_elem

        # Corregir cada empleado
        for dat_elem in ret_rel_dep.findall('datRetRelDep'):
            empleado = dat_elem.find('empleado')
            if empleado is not None:
                corregir_empleado(empleado)
                ordenar_elementos(empleado, ORDEN_EMPLEADO)
            ordenar_elementos(dat_elem, ORDEN_DAT_RET_REL_DEP)
            empleados_procesados += 1

    return root, empleados_procesados, duplicados


def xml_to_string(root):
    """Convierte el arbol XML a string formateado."""
    from xml.dom import minidom

    xml_string = ET.tostring(root, encoding='unicode')
    dom = minidom.parseString(xml_string)
    xml_formateado = dom.toprettyxml(indent='    ')

    # Limpiar lineas vacias
    lineas = [l for l in xml_formateado.split('\n') if l.strip()]

    # Reemplazar declaracion XML
    if lineas and lineas[0].startswith('<?xml'):
        lineas[0] = '<?xml version="1.0" encoding="ISO-8859-1" standalone="yes"?>'

    return '\n'.join(lineas)


# ============================================================================
# FUNCIONES DE CONVERSION A EXCEL (desde xml_to_excel.py)
# ============================================================================

def extraer_datos_empleado(empleado_elem):
    """Extrae los datos de un elemento <empleado>."""
    return {child.tag: (child.text or '') for child in empleado_elem}


def extraer_datos_dat_ret_rel_dep(dat_elem):
    """Extrae todos los datos de un <datRetRelDep>."""
    datos = {}

    empleado = dat_elem.find('empleado')
    if empleado is not None:
        datos.update(extraer_datos_empleado(empleado))

    for child in dat_elem:
        if child.tag != 'empleado':
            datos[child.tag] = child.text or ''

    return datos


def extraer_metadatos(root):
    """Extrae los metadatos del RDEP."""
    metadatos = {}
    for tag in ['numRuc', 'anio', 'tipoEmpleador', 'enteSegSocial']:
        elem = root.find(tag)
        metadatos[tag] = elem.text if elem is not None and elem.text else ''
    return metadatos


def crear_excel_en_memoria(root):
    """Crea un archivo Excel en memoria desde el XML."""
    workbook = xlwt.Workbook(encoding='utf-8')

    # Estilos
    estilo_header = xlwt.XFStyle()
    font_header = xlwt.Font()
    font_header.bold = True
    estilo_header.font = font_header

    estilo_dato = xlwt.XFStyle()

    # Hoja de metadatos
    metadatos = extraer_metadatos(root)
    hoja_meta = workbook.add_sheet(HOJA_METADATOS)

    for col, (tag, nombre_excel) in enumerate(COLUMNAS_METADATOS):
        hoja_meta.write(0, col, nombre_excel, estilo_header)
        hoja_meta.write(1, col, metadatos.get(tag, ''), estilo_dato)
        hoja_meta.col(col).width = max(4000, len(nombre_excel) * 280)

    # Hoja de empleados
    hoja_emp = workbook.add_sheet(HOJA_EMPLEADOS)
    columnas = obtener_todas_las_columnas()

    for col, (tag_xml, nombre_excel) in enumerate(columnas):
        hoja_emp.write(0, col, nombre_excel, estilo_header)
        hoja_emp.col(col).width = max(3000, min(15000, len(nombre_excel) * 280))

    # Extraer empleados
    ret_rel_dep = root.find('retRelDep')
    if ret_rel_dep is not None:
        for fila, dat_elem in enumerate(ret_rel_dep.findall('datRetRelDep'), start=1):
            datos = extraer_datos_dat_ret_rel_dep(dat_elem)
            for col, (tag_xml, _) in enumerate(columnas):
                valor = datos.get(tag_xml, '')
                try:
                    if '.' in str(valor):
                        hoja_emp.write(fila, col, float(valor), estilo_dato)
                    elif valor.isdigit() and len(valor) < 10:
                        hoja_emp.write(fila, col, int(valor), estilo_dato)
                    else:
                        hoja_emp.write(fila, col, valor, estilo_dato)
                except (ValueError, AttributeError):
                    hoja_emp.write(fila, col, valor, estilo_dato)

    # Guardar en memoria
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


# ============================================================================
# INTERFAZ PRINCIPAL
# ============================================================================

def main():
    st.set_page_config(
        page_title="RDEP Tools",
        page_icon="📄",
        layout="centered"
    )

    st.title("📄 RDEP Tools")
    st.markdown("Corrector y conversor de archivos RDEP XML")

    # Verificar autenticacion
    if not check_password():
        st.stop()

    # Boton de cerrar sesion
    if st.sidebar.button("Cerrar sesion"):
        st.session_state["authenticated"] = None
        st.rerun()

    st.sidebar.success("Sesion activa")

    # Subir archivo
    st.header("1. Subir archivo XML")
    uploaded_file = st.file_uploader(
        "Arrastra o selecciona un archivo RDEP XML",
        type=['xml'],
        help="Archivo XML generado por la plataforma RDEP"
    )

    if uploaded_file is not None:
        # Leer contenido
        try:
            contenido = uploaded_file.read()
            # Intentar decodificar
            for encoding in ['utf-8', 'latin-1']:
                try:
                    contenido_str = contenido.decode(encoding)
                    ET.fromstring(contenido_str)  # Validar XML
                    break
                except (UnicodeDecodeError, ET.ParseError):
                    continue
            else:
                st.error("No se pudo leer el archivo XML")
                st.stop()

            st.success(f"Archivo cargado: {uploaded_file.name}")

            # Opcion de corregir
            st.header("2. Procesar archivo")
            corregir = st.checkbox("Aplicar correcciones automaticas", value=True)

            if st.button("Procesar", type="primary"):
                with st.spinner("Procesando..."):
                    if corregir:
                        root, num_empleados, duplicados = procesar_xml(contenido_str)

                        st.success(f"Procesados {num_empleados} empleados")

                        if duplicados:
                            st.warning(f"Se encontraron {len(duplicados)} duplicados (se mantuvo el ultimo):")
                            for dup in duplicados:
                                st.write(f"  - ID: {dup}")
                    else:
                        root = ET.fromstring(contenido_str)
                        ret_rel_dep = root.find('retRelDep')
                        num_empleados = len(ret_rel_dep.findall('datRetRelDep')) if ret_rel_dep else 0
                        st.info(f"Archivo cargado sin correcciones ({num_empleados} empleados)")

                    # Guardar en session state
                    st.session_state['root'] = root
                    st.session_state['filename'] = uploaded_file.name.replace('.xml', '')
                    st.session_state['processed'] = True

            # Descargas
            if st.session_state.get('processed'):
                st.header("3. Descargar archivos")

                root = st.session_state['root']
                filename = st.session_state['filename']

                col1, col2 = st.columns(2)

                with col1:
                    # XML corregido
                    xml_corregido = xml_to_string(root)
                    st.download_button(
                        label="📥 Descargar XML corregido",
                        data=xml_corregido.encode('latin-1'),
                        file_name=f"{filename}_corregido.xml",
                        mime="application/xml"
                    )

                with col2:
                    # Excel
                    excel_data = crear_excel_en_memoria(root)
                    st.download_button(
                        label="📥 Descargar Excel",
                        data=excel_data,
                        file_name=f"{filename}.xls",
                        mime="application/vnd.ms-excel"
                    )

        except Exception as e:
            st.error(f"Error: {str(e)}")


if __name__ == '__main__':
    main()
