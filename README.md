# URBE Validator

Validador de normas URBE para documentos Word (.docx). Verifica que los Trabajos Especiales de Grado cumplan con las normas establecidas en el **Manual de Normas para la Elaboracion y Presentacion del Trabajo Especial de Grado** de la Universidad Privada Dr. Rafael Belloso Chacin (URBE).

## Instalacion

```bash
npm install
```

## Uso

```bash
node index.js <archivo.docx>
```

Ejemplo:

```bash
node index.js "Capitulo 2.docx"
```

El script retorna exit code `0` si el documento cumple y `1` si tiene errores.

## Reglas validadas

### Configuracion de pagina

| Regla | Valor requerido |
|---|---|
| Tamano de pagina | Carta (21.59cm x 27.94cm) |
| Margen izquierdo | 4 cm |
| Margen derecho | 3 cm |
| Margen superior | 3 cm |
| Margen inferior | 3 cm |

### Parrafos normales

| Regla | Valor requerido |
|---|---|
| Interlineado | Doble (2.0) |
| Sangria primera linea | 1 cm (5 espacios) |
| Lineas por parrafo | Entre 4 y 10 |
| Fuente | Arial |
| Tamano de fuente | 12pt |

### Titulos

| Regla | Valor requerido |
|---|---|
| Interlineado | Entre 1.0 y 1.5 |
| Formato | Mayusculas + negrita |
| Fuente | Arial 12pt |

### Citas largas (40+ palabras)

| Regla | Valor requerido |
|---|---|
| Interlineado | Sencillo (1.0) |
| Sangria izquierda | 1 cm |
| Sangria derecha | 1 cm |
| Sin comillas | Se presentan en parrafo aparte |

## Deteccion automatica

El validador detecta automaticamente:

- **Titulos**: Por estilo Heading de Word o por formato (negrita + mayusculas + interlineado <= 1.5)
- **Subpuntos**: Texto en negrita y mayusculas pero con interlineado doble (se validan como parrafos)
- **Portadas de capitulo**: Titulos decorativos con fuente mayor a 12pt (se ignoran)
- **Citas largas**: Parrafos con 40+ palabras, sangria bilateral e interlineado sencillo
- **Fragmentos de continuacion**: Parrafos cortados por salto de pagina (se ignoran)
- **Herencia de estilos**: Resuelve propiedades desde docDefaults, estilo Normal y estilos heredados
- **Theme fonts**: Resuelve fuentes de tema (minorHAnsi, majorHAnsi) a nombres reales

## Ejemplo de salida

```
Archivo: Capitulo 2.docx
============================================================

  Se encontraron errores en 5 elemento(s):

  TITULO 3: "MARCO TEORICO"
    - Interlineado titulo: 1.5, se requiere entre 1.0 y 1.5

  PARRAFO 7: "De principio, se muestra la investigacion..."
    - Lineas estimadas: ~3 (222 chars), se requieren entre 4 y 10

  PARRAFO 25: "Segun Parker, Van Alstyne y Choudary (2016, p. 12):"
    - Sangria primera linea: no definida, se requiere 1 cm

============================================================
  TOTAL: 5 error(es).
```

## Dependencias

- [jszip](https://www.npmjs.com/package/jszip) - Lectura de archivos .docx (formato ZIP)

## Tolerancia

Las comparaciones numericas tienen una tolerancia del 5% para contemplar redondeos de Word. Por ejemplo, un interlineado de 470 twips se considera valido como doble espacio (480 twips).

## Referencia tecnica

El validador lee directamente el XML interno del archivo .docx:

- `word/document.xml` - Contenido del documento (parrafos, runs, propiedades)
- `word/styles.xml` - Definiciones de estilos y valores por defecto
- `word/theme/theme1.xml` - Mapeo de fuentes de tema

### Unidades

| Unidad | Equivalencia |
|---|---|
| 1 cm | 567 twips |
| 1 pulgada | 1440 twips |
| 12pt (fuente) | 24 half-points |
| Interlineado 1.0 | 240 (lineRule=auto) |
| Interlineado 2.0 | 480 (lineRule=auto) |
