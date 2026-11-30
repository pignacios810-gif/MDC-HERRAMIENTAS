# Instrucciones para trabajar en MDC-HERRAMIENTAS

Este repositorio es **público** y GitHub Pages publica **todos** sus archivos. Cualquiera puede ver y descargar lo que se suba aquí, con todo su historial.

## Antes de cambiar una herramienta

1. Clona también el repositorio privado `pignacios810-gif/MDC-REGLAS` y lee `<carpeta-de-la-herramienta>/REGLAS.md`. Ahí están las reglas que Paulino ya fijó. No las cambies a menos que él lo pida.
2. Si `MDC-REGLAS` no existe o no tienes acceso, avísale a Paulino. No escribas las reglas en este repositorio.
3. Trae la última versión antes de editar (`git fetch --depth=50 origin main` y rebase sobre `origin/main`). Otros chats trabajan en las mismas herramientas. Si chocas con un cambio que ya subió otro chat, conserva ese cambio y avisa.

## Al terminar

1. Sube el cambio de la herramienta en el mismo turno, para que la liga de Pages quede al día.
2. Actualiza el `REGLAS.md` de la herramienta en `MDC-REGLAS` con lo que se agregó, se cambió o se quitó a propósito, y súbelo.
3. Antes de cada push corre `python3 revisar_datos.py`. Si reporta algo, quítalo. Revisa también a mano que no haya nombres de clientes o de personas ni números de expediente, tampoco en comentarios del código ni en la descripción del cambio.
4. Registra los cambios con un correo `noreply`, nunca con un correo personal.

## Lo que nunca se sube a GitHub

Documentos reales de clientes (INE, CSF, estados de cuenta, contratos, KYC llenos), ni aquí ni en `MDC-REGLAS`. Las pruebas se hacen con datos inventados.

## Cómo está armado

- Cada herramienta vive en su carpeta como `index.html`, y la portada `index.html` tiene la liga a cada una.
- Las herramientas leen los archivos dentro del navegador, no los mandan a ningún servidor y no requieren cuenta de Claude.
- Encabezado común: clases `.hero`, `.eyebrow` ("Finsus · Anticipa · Mesa de control"), `.lead` y `.privacy`, como en `kyc-pm/index.html`.
- Para subir: `git -c push.negotiate=true push origin main`.
