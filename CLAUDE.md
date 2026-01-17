# RDEP Tools - Guia para Claude Code

## Resumen del Proyecto

Herramientas para procesar archivos RDEP (Retenciones en Relacion de Dependencia) del SRI Ecuador:
- Corrector automatico de XML con errores
- Conversor bidireccional XML <-> Excel
- Aplicacion web con Streamlit

## Estructura del Proyecto

```
RDEP_traductors/
├── app.py                 # Aplicacion web Streamlit
├── rdep_corrector.py      # Script CLI para corregir XML
├── xml_to_excel.py        # Script CLI: XML -> Excel
├── excel_to_xml.py        # Script CLI: Excel -> XML
├── rdep_utils.py          # Modulo de utilidades compartidas
├── requirements.txt       # Dependencias Python
├── .streamlit/
│   ├── secrets.toml       # Credenciales (NO en git)
│   └── secrets.toml.example
├── .gitignore
└── tests/                 # Tests (por crear)
```

## Comandos Principales

```bash
# Instalar dependencias
pip install -r requirements.txt

# Corregir XML
python rdep_corrector.py entrada.xml salida.xml

# Convertir XML a Excel
python xml_to_excel.py entrada.xml salida.xls

# Convertir Excel a XML
python excel_to_xml.py entrada.xls salida.xml

# Ejecutar app web localmente
streamlit run app.py
```

## Correcciones que Aplica el Sistema

1. **Nombres**: Mayusculas, sin tildes, espacios simples
2. **estab**: Formato 3 digitos (001)
3. **residenciaTrab**: "01" (Ecuador)
4. **paisResidencia**: "593" (Ecuador)
5. **enfcatastro**: "SI" o "NO" (texto)
6. **idDiscap**: 3 digitos (999)
7. **Duplicados**: Detecta y mantiene ultimo registro
8. **Metadatos**: Agrega enteSegSocial: IESS si falta

## Formato Excel

Debe coincidir con el formato oficial del SRI:
- Hoja "Datos Empleador": 4 columnas horizontales
- Hoja "Retenciones Trabajadores": 44 columnas

Ver `Ejemplo Excel.xls` como referencia.

## Despliegue en Streamlit Cloud

1. Subir repo a GitHub
2. Ir a https://share.streamlit.io
3. Conectar con GitHub
4. Seleccionar repo y branch main
5. En Settings > Secrets, agregar:
   ```toml
   [credentials]
   username = "usuario"
   password = "contrasena_segura"
   ```

## Notas para Desarrollo

### Archivos de Entrada Validos
- `RDEP2025_valido.xml`: Ejemplo de XML correcto
- `Ejemplo XML.xml`: Otro ejemplo valido
- `Ejemplo Excel.xls`: Formato Excel oficial

### Archivos con Errores (para testing)
- `RDEP_2025.xml`: XML con errores tipicos de la plataforma

### Agregar Nuevas Correcciones

1. Agregar funcion en `rdep_utils.py`
2. Actualizar `corregir_empleado()` en `rdep_corrector.py`
3. Actualizar `aplicar_correcciones()` en `excel_to_xml.py`
4. Actualizar `corregir_empleado()` en `app.py`

### Tests Recomendados

```python
# test_correcciones.py
def test_normalizar_nombre():
    assert normalizar_nombre("García López") == "GARCIA LOPEZ"
    assert normalizar_nombre("Mejía  García") == "MEJIA GARCIA"

def test_corregir_estab():
    assert corregir_estab("1") == "001"
    assert corregir_estab("01") == "001"
```

## Dependencias Criticas

- `xlrd==1.2.0`: Version especifica requerida para leer .xls
- `xlwt>=1.3.0`: Para escribir .xls
- `streamlit>=1.28.0`: Para la app web
