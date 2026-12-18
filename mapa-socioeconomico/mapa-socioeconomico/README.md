# Mapa socioeconómico y demográfico

App en Streamlit: se llena una tabla o se sube un Excel y entrega indicadores, índices, mapas con interpretación y un informe simple en Word, PDF y Excel.

## Publicarla
1. En GitHub cree un repositorio, por ejemplo `mapa-socioeconomico`.
2. Pulse **Add file > Upload files**, arrastre **todos los archivos** de esta carpeta (no el ZIP) y pulse **Commit changes**.
3. En https://share.streamlit.io pulse **Create app**, elija el repositorio, la rama `main` y el archivo `app.py`, y pulse **Deploy**.

En su computadora: `pip install -r requirements.txt` y luego `streamlit run app.py`.

## Uso
1. **Datos**: suba un Excel (`plantilla_datos.xlsx` o uno suyo con encabezados parecidos) o llene la tabla. Solo «Territorio» es obligatorio. Puede añadir columnas numéricas propias.
2. Revise las pestañas de demografía, situación socioeconómica e índices.
3. **Informe**: elija los mapas, genere y descargue.

## Índices
- **IDT**: salud, educación e ingreso (media geométrica). Sigue la lógica del IDH, pero **no es el IDH oficial**.
- **ICS**: promedio de coberturas de agua, desagüe, electricidad e internet.
- **IVS**: pobreza, analfabetismo, anemia infantil y déficit de servicios, con pesos modificables.

Los pesos, rangos y niveles del ICS y del IVS son supuestos de la herramienta: justifíquelos si los usa en una tesis.

## Mapas
Límites simplificados de [juaneladio/peru-geojson](https://github.com/juaneladio/peru-geojson). Son referenciales y no incluyen algunos distritos (por ejemplo, La Yarada-Los Palos). Para otras zonas cargue su GeoJSON en WGS84 o escriba latitud y longitud. El ubigeo es el del INEI, no el de RENIEC.

`datos_ejemplo_FICTICIOS.xlsx` usa distritos reales con **cifras inventadas**; no las cite.

## Archivos
`app.py` pantalla, `motor.py` cálculos e interpretaciones, `mapas.py` mapas y gráficos, `informe.py` Word, PDF y Excel.
