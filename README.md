# Fotos Altavista (app de celular)

App web para fechar y ordenar fotos de campo desde el celular y guardarlas directo en SharePoint (carpeta CLIENTES).

Dirección: https://eduardodlj.github.io/fechador-fotos/

## Observaciones
La pestaña **Observaciones** anota lo que se ve en cada elemento (competencia, árboles, deterioro, iluminación…), con fotos. Funciona sin señal y luego se sube a `OPERACIONES\APP CAMPO\OBSERVACIONES\CÓDIGO`. La lista compartida y los tipos agregados están en `OPERACIONES\APP CAMPO\observaciones.json` (no borrar).

## Para que funcione
Abrir `config.js` y pegar los dos datos del registro de la app en Microsoft Entra:
- `clientId`: "Id. de aplicación (cliente)"
- `tenantId`: "Id. de directorio (inquilino)"

En Entra, la app debe ser de tipo **SPA** con esta URI de redirección: `https://eduardodlj.github.io/fechador-fotos/`

## Carpeta del año
Desde 2027 las fotos van en `CLIENTES\2027\CLIENTE\...`. El año sale de la fecha de la foto; las de 2026 siguen directo en `CLIENTES\CLIENTE\...`. La lista de clientes junta los de siempre con los de cada carpeta de año, y la carpeta del cliente en el año nuevo se crea al subir la primera foto.
