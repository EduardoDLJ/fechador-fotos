# Fotos Altavista (app de celular)

App web para fechar y ordenar fotos de campo desde el celular y guardarlas directo en SharePoint (carpeta CLIENTES).

Dirección: https://eduardodlj.github.io/fechador-fotos/

## Para que funcione
Abrir `config.js` y pegar los dos datos del registro de la app en Microsoft Entra:
- `clientId`: "Id. de aplicación (cliente)"
- `tenantId`: "Id. de directorio (inquilino)"

En Entra, la app debe ser de tipo **SPA** con esta URI de redirección: `https://eduardodlj.github.io/fechador-fotos/`
