#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tests de integracion para rdep_corrector.py

Ejecutar con:
    python -m pytest tests/test_corrector.py -v
"""

import sys
import os
import tempfile
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from rdep_corrector import procesar_rdep


class TestProcesarRdep:
    """Tests de integracion para procesar_rdep."""

    def test_corrige_nombre_con_tildes(self):
        """Verifica que los nombres se normalicen correctamente."""
        xml_entrada = """<?xml version="1.0" encoding="UTF-8"?>
        <rdep>
            <numRuc>0992581441001</numRuc>
            <anio>2025</anio>
            <tipoEmpleador>PRIVADO_MIXTO</tipoEmpleador>
            <retRelDep>
                <datRetRelDep>
                    <empleado>
                        <benGalpg>NO</benGalpg>
                        <enfcatastro>01</enfcatastro>
                        <numCargRebGastPers>0</numCargRebGastPers>
                        <tipIdRet>C</tipIdRet>
                        <idRet>0920131414</idRet>
                        <apellidoTrab>García López</apellidoTrab>
                        <nombreTrab>María José</nombreTrab>
                        <estab>01</estab>
                        <residenciaTrab>None</residenciaTrab>
                        <paisResidencia></paisResidencia>
                        <aplicaConvenio>NA</aplicaConvenio>
                        <tipoTrabajDiscap>1</tipoTrabajDiscap>
                        <porcentajeDiscap>0</porcentajeDiscap>
                        <tipIdDiscap>N</tipIdDiscap>
                        <idDiscap>9999</idDiscap>
                    </empleado>
                    <suelSal>1000</suelSal>
                    <sobSuelComRemu>0</sobSuelComRemu>
                    <partUtil>0</partUtil>
                    <intGrabGen>0</intGrabGen>
                    <impRentEmpl>0</impRentEmpl>
                    <decimTer>0</decimTer>
                    <decimCuar>0</decimCuar>
                    <fondoReserva>0</fondoReserva>
                    <salarioDigno>0</salarioDigno>
                    <otrosIngRenGrav>0</otrosIngRenGrav>
                    <ingGravConEsteEmpl>0</ingGravConEsteEmpl>
                    <sisSalNet>1</sisSalNet>
                    <apoPerIess>0</apoPerIess>
                    <aporPerIessConOtrosEmpls>0</aporPerIessConOtrosEmpls>
                    <deducVivienda>0</deducVivienda>
                    <deducSalud>0</deducSalud>
                    <deducEducartcult>0</deducEducartcult>
                    <deducAliement>0</deducAliement>
                    <deducVestim>0</deducVestim>
                    <deduccionTurismo>0</deduccionTurismo>
                    <exoDiscap>0</exoDiscap>
                    <exoTerEd>0</exoTerEd>
                    <basImp>0</basImp>
                    <impRentCaus>0</impRentCaus>
                    <rebajaGastosPersonales>0</rebajaGastosPersonales>
                    <impuestoRentaRebajaGastosPersonales>0</impuestoRentaRebajaGastosPersonales>
                    <valRetAsuOtrosEmpls>0</valRetAsuOtrosEmpls>
                    <valImpAsuEsteEmpl>0</valImpAsuEsteEmpl>
                    <valRet>0</valRet>
                </datRetRelDep>
            </retRelDep>
        </rdep>
        """

        with tempfile.NamedTemporaryFile(mode='w', suffix='.xml', delete=False, encoding='utf-8') as f_in:
            f_in.write(xml_entrada)
            archivo_entrada = f_in.name

        with tempfile.NamedTemporaryFile(mode='w', suffix='.xml', delete=False, encoding='utf-8') as f_out:
            archivo_salida = f_out.name

        try:
            procesar_rdep(archivo_entrada, archivo_salida)

            # Leer archivo de salida
            tree = ET.parse(archivo_salida)
            root = tree.getroot()

            empleado = root.find('.//empleado')

            # Verificar correcciones
            assert empleado.find('apellidoTrab').text == 'GARCIA LOPEZ'
            assert empleado.find('nombreTrab').text == 'MARIA JOSE'
            assert empleado.find('estab').text == '001'
            assert empleado.find('residenciaTrab').text == '01'
            assert empleado.find('paisResidencia').text == '593'
            assert empleado.find('enfcatastro').text == 'NO'
            assert empleado.find('idDiscap').text == '999'
            assert empleado.find('tipoTrabajDiscap').text == '01'

            # Verificar que se agrego enteSegSocial
            assert root.find('enteSegSocial').text == 'IESS'

        finally:
            os.unlink(archivo_entrada)
            os.unlink(archivo_salida)

    def test_detecta_duplicados(self):
        """Verifica que los duplicados se detecten y se mantenga el ultimo."""
        xml_entrada = """<?xml version="1.0" encoding="UTF-8"?>
        <rdep>
            <numRuc>0992581441001</numRuc>
            <anio>2025</anio>
            <tipoEmpleador>PRIVADO_MIXTO</tipoEmpleador>
            <retRelDep>
                <datRetRelDep>
                    <empleado>
                        <benGalpg>NO</benGalpg>
                        <enfcatastro>NO</enfcatastro>
                        <numCargRebGastPers>0</numCargRebGastPers>
                        <tipIdRet>C</tipIdRet>
                        <idRet>1234567890</idRet>
                        <apellidoTrab>PRIMERO</apellidoTrab>
                        <nombreTrab>EMPLEADO</nombreTrab>
                        <estab>001</estab>
                        <residenciaTrab>01</residenciaTrab>
                        <paisResidencia>593</paisResidencia>
                        <aplicaConvenio>NA</aplicaConvenio>
                        <tipoTrabajDiscap>01</tipoTrabajDiscap>
                        <porcentajeDiscap>0</porcentajeDiscap>
                        <tipIdDiscap>N</tipIdDiscap>
                        <idDiscap>999</idDiscap>
                    </empleado>
                    <suelSal>1000</suelSal>
                    <sobSuelComRemu>0</sobSuelComRemu>
                    <partUtil>0</partUtil>
                    <intGrabGen>0</intGrabGen>
                    <impRentEmpl>0</impRentEmpl>
                    <decimTer>0</decimTer>
                    <decimCuar>0</decimCuar>
                    <fondoReserva>0</fondoReserva>
                    <salarioDigno>0</salarioDigno>
                    <otrosIngRenGrav>0</otrosIngRenGrav>
                    <ingGravConEsteEmpl>0</ingGravConEsteEmpl>
                    <sisSalNet>1</sisSalNet>
                    <apoPerIess>0</apoPerIess>
                    <aporPerIessConOtrosEmpls>0</aporPerIessConOtrosEmpls>
                    <deducVivienda>0</deducVivienda>
                    <deducSalud>0</deducSalud>
                    <deducEducartcult>0</deducEducartcult>
                    <deducAliement>0</deducAliement>
                    <deducVestim>0</deducVestim>
                    <deduccionTurismo>0</deduccionTurismo>
                    <exoDiscap>0</exoDiscap>
                    <exoTerEd>0</exoTerEd>
                    <basImp>0</basImp>
                    <impRentCaus>0</impRentCaus>
                    <rebajaGastosPersonales>0</rebajaGastosPersonales>
                    <impuestoRentaRebajaGastosPersonales>0</impuestoRentaRebajaGastosPersonales>
                    <valRetAsuOtrosEmpls>0</valRetAsuOtrosEmpls>
                    <valImpAsuEsteEmpl>0</valImpAsuEsteEmpl>
                    <valRet>0</valRet>
                </datRetRelDep>
                <datRetRelDep>
                    <empleado>
                        <benGalpg>NO</benGalpg>
                        <enfcatastro>NO</enfcatastro>
                        <numCargRebGastPers>0</numCargRebGastPers>
                        <tipIdRet>C</tipIdRet>
                        <idRet>1234567890</idRet>
                        <apellidoTrab>ULTIMO</apellidoTrab>
                        <nombreTrab>EMPLEADO</nombreTrab>
                        <estab>001</estab>
                        <residenciaTrab>01</residenciaTrab>
                        <paisResidencia>593</paisResidencia>
                        <aplicaConvenio>NA</aplicaConvenio>
                        <tipoTrabajDiscap>01</tipoTrabajDiscap>
                        <porcentajeDiscap>0</porcentajeDiscap>
                        <tipIdDiscap>N</tipIdDiscap>
                        <idDiscap>999</idDiscap>
                    </empleado>
                    <suelSal>2000</suelSal>
                    <sobSuelComRemu>0</sobSuelComRemu>
                    <partUtil>0</partUtil>
                    <intGrabGen>0</intGrabGen>
                    <impRentEmpl>0</impRentEmpl>
                    <decimTer>0</decimTer>
                    <decimCuar>0</decimCuar>
                    <fondoReserva>0</fondoReserva>
                    <salarioDigno>0</salarioDigno>
                    <otrosIngRenGrav>0</otrosIngRenGrav>
                    <ingGravConEsteEmpl>0</ingGravConEsteEmpl>
                    <sisSalNet>1</sisSalNet>
                    <apoPerIess>0</apoPerIess>
                    <aporPerIessConOtrosEmpls>0</aporPerIessConOtrosEmpls>
                    <deducVivienda>0</deducVivienda>
                    <deducSalud>0</deducSalud>
                    <deducEducartcult>0</deducEducartcult>
                    <deducAliement>0</deducAliement>
                    <deducVestim>0</deducVestim>
                    <deduccionTurismo>0</deduccionTurismo>
                    <exoDiscap>0</exoDiscap>
                    <exoTerEd>0</exoTerEd>
                    <basImp>0</basImp>
                    <impRentCaus>0</impRentCaus>
                    <rebajaGastosPersonales>0</rebajaGastosPersonales>
                    <impuestoRentaRebajaGastosPersonales>0</impuestoRentaRebajaGastosPersonales>
                    <valRetAsuOtrosEmpls>0</valRetAsuOtrosEmpls>
                    <valImpAsuEsteEmpl>0</valImpAsuEsteEmpl>
                    <valRet>0</valRet>
                </datRetRelDep>
            </retRelDep>
        </rdep>
        """

        with tempfile.NamedTemporaryFile(mode='w', suffix='.xml', delete=False, encoding='utf-8') as f_in:
            f_in.write(xml_entrada)
            archivo_entrada = f_in.name

        with tempfile.NamedTemporaryFile(mode='w', suffix='.xml', delete=False, encoding='utf-8') as f_out:
            archivo_salida = f_out.name

        try:
            procesar_rdep(archivo_entrada, archivo_salida)

            # Leer archivo de salida
            tree = ET.parse(archivo_salida)
            root = tree.getroot()

            # Verificar que solo hay un empleado (el duplicado fue eliminado)
            empleados = root.findall('.//datRetRelDep')
            assert len(empleados) == 1

            # Verificar que se mantuvo el ultimo (apellido ULTIMO, sueldo 2000)
            empleado = empleados[0].find('empleado')
            assert empleado.find('apellidoTrab').text == 'ULTIMO'
            assert empleados[0].find('suelSal').text == '2000'

        finally:
            os.unlink(archivo_entrada)
            os.unlink(archivo_salida)


if __name__ == '__main__':
    import pytest
    pytest.main([__file__, '-v'])
