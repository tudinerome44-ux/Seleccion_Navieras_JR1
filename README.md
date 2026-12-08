# Selección óptima de naviera

Aplicación de J&R Global Logistic para comparar cotizaciones de flete y costos logísticos en destino, con el presupuesto y el plazo de cada operación.

## Ejecutar en Windows con VS Code

Abre la carpeta extraída en VS Code y ejecuta en la terminal con Python 3.11 o 3.12.

~~~powershell
pip install -r requirements.txt
streamlit run app.py
~~~

Abre la dirección local que indique la terminal. Las pestañas FCL y LCL cargan sus respectivos ejemplos. Pulsa **Resolver** para ver la recomendación, los motivos de descarte y las descargas en PDF y Excel.

Los cubos predeterminados son ilustrativos. Para aplicar tarifas propias, carga en la barra lateral un Excel con las hojas **FCL** y **LCL**, siguiendo el formato de **datos_cubos.xlsx**. El volumen LCL admitido por el modelo es mayor que 0 y de hasta 15 m³.

## Comprobar los ejemplos

~~~powershell
python cubo_navieras.py --json ejemplo_fcl.json
python cubo_navieras.py --json ejemplo_lcl.json
~~~

| Ejemplo | Naviera elegida | Costo total con los cubos generados | Tránsito |
| --- | --- | ---: | ---: |
| FCL | OOCL | USD 3,180.37 | 31 días |
| LCL | CMA CGM | USD 1,133.59 | 43 días |

Estos son los resultados del modelo y los JSON incluidos. Los importes de referencia de USD 3,584.12 y USD 1,294.87 no se reproducen con los archivos adjuntos. **cubo_navieras.py** se conserva tal como venía en el proyecto. La app usa el método informado por el modelo, que recurre a enumeración cuando CBC no está disponible.
