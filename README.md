# Mapa de Procesos · Refinería División Ventanas

Mapa editable en vivo. Página estática en GitHub Pages; los subprocesos (los de tres números) se guardan en Supabase.

## Puesta en marcha

1. **Supabase**: en el proyecto, abrir *SQL Editor → New query*, pegar el contenido de `supabase.sql` y presionar *Run* (una sola vez).
2. **Claves**: en *Project Settings → API* copiar la **Project URL** y la clave pública **anon** (pestaña *Legacy API keys*). Pegarlas al inicio del script de `index.html`, en `SUPABASE_URL` y `SUPABASE_KEY`.
   - Nunca usar la clave `service_role` ni la contraseña de la cuenta.
3. **GitHub Pages**: subir `index.html` al repositorio y activar *Settings → Pages → Deploy from a branch → main / root*.

## Uso

- Círculo gris = subproceso por validar · verde = validado.
- En cada subproceso: ✓ confirmar (validar), ✎ editar, 🗑 eliminar. Editar o agregar deja el subproceso validado.
- «+ Agregar subproceso» al final de cada lista (botón «Ver detalle»).
- Cada cambio queda en la tabla `historial` de Supabase.
- Sin control de acceso: cualquiera con el link puede editar.
