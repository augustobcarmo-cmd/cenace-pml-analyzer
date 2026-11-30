# Nodos guardados (registro)

`nodos.json` lista los NodosP cuyo historial de PML (MTR) se guarda en la rama `datos`.

- La app (https://pml-cenace-mx.streamlit.app) agrega o quita nodos con los botones **💾 Guardar historial** y **Dejar de guardar** del informe. Para eso usa el secreto `GITHUB_DATOS_TOKEN` de Streamlit.
- A mano: agrega `"CLAVE": {}` dentro de `"nodos"` (o borra la línea) y confirma el cambio.
- La GitHub Action «Actualizar historial de PML (MTR)» lee este archivo: baja el historial completo de los nodos nuevos, suma los días nuevos de los demás (9:37 y 17:37, CDMX) y borra de `datos` los que salieron. Corre sola cuando la app guarda o quita un nodo; tras un cambio a mano, espera a la siguiente corrida o lánzala con *Actions → Actualizar historial de PML (MTR) → Run workflow*.
