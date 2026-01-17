#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tests para rdep_utils.py

Ejecutar con:
    python -m pytest tests/
    python -m pytest tests/test_rdep_utils.py -v
"""

import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from rdep_utils import (
    quitar_tildes,
    normalizar_nombre,
    corregir_estab,
    corregir_id_discap,
    corregir_residencia_trab,
    corregir_pais_residencia,
    corregir_enfcatastro,
    corregir_tipo_trabaj_discap,
)


class TestQuitarTildes:
    """Tests para la funcion quitar_tildes."""

    def test_vocales_minusculas(self):
        assert quitar_tildes("áéíóú") == "aeiou"

    def test_vocales_mayusculas(self):
        assert quitar_tildes("ÁÉÍÓÚ") == "AEIOU"

    def test_ene(self):
        assert quitar_tildes("niño") == "nino"
        assert quitar_tildes("NIÑO") == "NINO"

    def test_texto_mixto(self):
        assert quitar_tildes("García López") == "Garcia Lopez"

    def test_texto_sin_tildes(self):
        assert quitar_tildes("GARCIA LOPEZ") == "GARCIA LOPEZ"

    def test_texto_vacio(self):
        assert quitar_tildes("") == ""

    def test_none(self):
        assert quitar_tildes(None) is None


class TestNormalizarNombre:
    """Tests para la funcion normalizar_nombre."""

    def test_mayusculas(self):
        assert normalizar_nombre("garcía") == "GARCIA"

    def test_quita_tildes(self):
        assert normalizar_nombre("García") == "GARCIA"

    def test_espacios_multiples(self):
        assert normalizar_nombre("Mejía  García") == "MEJIA GARCIA"

    def test_espacios_inicio_fin(self):
        assert normalizar_nombre("  García  ") == "GARCIA"

    def test_nombre_completo(self):
        assert normalizar_nombre("Ramírez Fabara") == "RAMIREZ FABARA"

    def test_texto_vacio(self):
        assert normalizar_nombre("") == ""

    def test_none(self):
        assert normalizar_nombre(None) is None


class TestCorregirEstab:
    """Tests para la funcion corregir_estab."""

    def test_un_digito(self):
        assert corregir_estab("1") == "001"

    def test_dos_digitos(self):
        assert corregir_estab("01") == "001"

    def test_tres_digitos(self):
        assert corregir_estab("001") == "001"

    def test_numero_mayor(self):
        assert corregir_estab("12") == "012"

    def test_vacio(self):
        assert corregir_estab("") == "001"

    def test_none(self):
        assert corregir_estab(None) == "001"


class TestCorregirIdDiscap:
    """Tests para la funcion corregir_id_discap."""

    def test_cuatro_digitos_9999(self):
        assert corregir_id_discap("9999") == "999"

    def test_tres_digitos(self):
        assert corregir_id_discap("999") == "999"

    def test_valor_valido(self):
        assert corregir_id_discap("123") == "123"

    def test_vacio(self):
        assert corregir_id_discap("") == "999"

    def test_none(self):
        assert corregir_id_discap(None) == "999"


class TestCorregirResidenciaTrab:
    """Tests para la funcion corregir_residencia_trab."""

    def test_none_string(self):
        assert corregir_residencia_trab("None") == "01"

    def test_593(self):
        assert corregir_residencia_trab("593") == "01"

    def test_vacio(self):
        assert corregir_residencia_trab("") == "01"

    def test_valor_correcto(self):
        assert corregir_residencia_trab("01") == "01"

    def test_un_digito(self):
        assert corregir_residencia_trab("1") == "01"

    def test_none(self):
        assert corregir_residencia_trab(None) == "01"


class TestCorregirPaisResidencia:
    """Tests para la funcion corregir_pais_residencia."""

    def test_vacio(self):
        assert corregir_pais_residencia("") == "593"

    def test_espacios(self):
        assert corregir_pais_residencia("  ") == "593"

    def test_valor_correcto(self):
        assert corregir_pais_residencia("593") == "593"

    def test_otro_pais(self):
        assert corregir_pais_residencia("1") == "1"

    def test_none(self):
        assert corregir_pais_residencia(None) == "593"


class TestCorregirEnfcatastro:
    """Tests para la funcion corregir_enfcatastro."""

    def test_codigo_01(self):
        assert corregir_enfcatastro("01") == "NO"

    def test_codigo_02(self):
        assert corregir_enfcatastro("02") == "SI"

    def test_si_mayusculas(self):
        assert corregir_enfcatastro("SI") == "SI"

    def test_no_mayusculas(self):
        assert corregir_enfcatastro("NO") == "NO"

    def test_si_minusculas(self):
        assert corregir_enfcatastro("si") == "SI"

    def test_vacio(self):
        assert corregir_enfcatastro("") == "NO"

    def test_none(self):
        assert corregir_enfcatastro(None) == "NO"


class TestCorregirTipoTrabajDiscap:
    """Tests para la funcion corregir_tipo_trabaj_discap."""

    def test_un_digito(self):
        assert corregir_tipo_trabaj_discap("1") == "01"

    def test_dos_digitos(self):
        assert corregir_tipo_trabaj_discap("01") == "01"

    def test_valor_mayor(self):
        assert corregir_tipo_trabaj_discap("3") == "03"

    def test_vacio(self):
        assert corregir_tipo_trabaj_discap("") == "01"

    def test_none(self):
        assert corregir_tipo_trabaj_discap(None) == "01"


if __name__ == '__main__':
    import pytest
    pytest.main([__file__, '-v'])
