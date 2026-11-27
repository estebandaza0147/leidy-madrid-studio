# 💅 Leidy Madrid Studio

Sistema de gestión para el centro de estética **Leidy Madrid Studio**.
Aplicación web de un solo archivo (`index.html`), sin servidores ni bases de
datos externas: los datos se guardan en el navegador del equipo. Funciona
**sin internet** y se puede instalar como app (PWA).

## ✨ Funciones
- Dashboard de bienvenida con ingresos del día, meta del mes y recordatorios.
- Registro de servicios del día (basado en la hoja real del negocio).
- Reserva de citas con abono y **calendario a color** por trabajadora.
- **Historial de clientas** + alerta de "clientas que no vuelven".
- **Recordatorios** y reactivación por WhatsApp.
- **Cierre de día** y **comisiones** por trabajadora (participación).
- Estadísticas del negocio.
- Ajustes con contraseña: usuarios, precios, trabajadoras, gastos, WhatsApp.
- **Actualizaciones por GitHub**: un botón dentro de la app descarga la
  última versión conservando todos los datos.

## 🚀 Uso
- **Local:** doble clic en `Abrir Leidy Madrid Studio.bat` (o en `index.html`).
- **En línea (recomendado para recibir actualizaciones):** publicar con
  GitHub Pages y abrir `https://USUARIO.github.io/REPO/`.

## 🔑 Accesos de prueba
Usuaria Leidy (admin) `1234` · Valentina `1111` · Ajustes `2026`.
Cámbialos en **Ajustes → Usuarios / Negocio**.

## 🔄 Publicar actualizaciones
Ver **[RELEASE-actualizaciones.txt](RELEASE-actualizaciones.txt)**.

## 🔒 Privacidad
Los datos de las clientas **nunca** se suben a GitHub: viven solo en el
equipo donde se usa la app. El `.gitignore` evita subir el Excel y las copias
de seguridad. **No subas** `LMSTUDIO 2026.xlsx` al repositorio.
