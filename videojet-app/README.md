# Videojet 1580 — App de Mantenimiento

## Estructura del proyecto

```
videojet-app/
├── index.html      ← App móvil (PWA) — se abre en cualquier navegador
├── manifest.json   ← Configuración para instalar como app
├── sw.js           ← Service worker (modo offline)
├── server.js       ← Backend que escribe al Excel en OneDrive
└── README.md
```

---

## Cómo desplegarlo (paso a paso)

### PARTE 1 — App móvil (index.html)

La app no requiere framework ni build. Es un archivo HTML puro.

**Opción A: Vercel (recomendado, gratis)**
1. Crea cuenta en https://vercel.com
2. Sube la carpeta `videojet-app/` a un repositorio GitHub
3. En Vercel: "New Project" → importa el repo → Deploy
4. Tu URL será algo como: `https://videojet-app.vercel.app`
5. Abre esa URL desde el celular → "Agregar a pantalla de inicio"

**Opción B: GitHub Pages (gratis)**
1. Sube los archivos a un repo público en GitHub
2. Settings → Pages → Branch: main → /root
3. URL: `https://[tu-usuario].github.io/videojet-app/`

---

### PARTE 2 — Backend (server.js)

El backend conecta la app con el Excel en OneDrive.

#### Paso 1: Registrar app en Azure AD
1. Ve a https://portal.azure.com
2. Azure Active Directory → App registrations → New registration
   - Nombre: "VideojetMantApp"
   - Tipo de cuenta: "Accounts in this organizational directory only"
3. Copiar el **Application (client) ID** y **Directory (tenant) ID**
4. Certificates & secrets → New client secret → Copiar el **Value**
5. API permissions → Add permission → Microsoft Graph → Application → Files.ReadWrite.All → Grant admin consent

#### Paso 2: Obtener el ID del archivo Excel
1. Sube el archivo `.xlsx` a OneDrive
2. Abre el archivo en Excel Online → copia la URL
3. La URL tiene el formato: `...id=XXXXXX...` — ese es tu `ONEDRIVE_FILE_ID`
4. Para el `DRIVE_ID`, llama a: `GET https://graph.microsoft.com/v1.0/me/drive` con un token de admin

#### Paso 3: Desplegar el backend en Vercel
1. En el mismo repo, el backend se despliega automáticamente
2. En Vercel → Settings → Environment Variables, agrega:
   ```
   TENANT_ID      = [tu tenant ID de Azure]
   CLIENT_ID      = [tu client ID de Azure]
   CLIENT_SECRET  = [tu client secret de Azure]
   ONEDRIVE_FILE_ID = [ID del archivo .xlsx]
   DRIVE_ID       = [ID del drive]
   ```
3. La API quedará en: `https://videojet-app.vercel.app/api` o similar

#### Paso 4: Conectar la app con el backend
1. Abre la app en el celular
2. Toca "Sincronizar" → Configurar
3. URL del backend: ingresa la URL de tu API de Vercel
4. Nombre del técnico: tu nombre
5. Guardar → listo

---

## Cómo funciona

```
Usuario (celular)
    ↓ llena formulario
App (PWA)
    ↓ guarda en localStorage (funciona offline)
    ↓ si hay internet → llama al backend
Backend (Node.js)
    ↓ obtiene token de Microsoft Graph
    ↓ escribe la fila en el Excel
OneDrive (.xlsx)
    ↓ actualizado en tiempo real
Supervisores pueden ver el Excel actualizado en OneDrive
```

---

## Dependencias del backend

```json
{
  "dependencies": {
    "express": "^4.18.2",
    "cors": "^2.8.5"
  }
}
```

Instalar: `npm install`
Correr local: `node server.js`

---

## Modo offline

Si el técnico no tiene internet al registrar:
- El registro se guarda localmente en el celular
- Aparece el contador "X pendientes" en el botón de sincronizar
- Cuando vuelve la conexión, se sincroniza automáticamente

---

## Notas importantes

- El Excel debe estar compartido en OneDrive con permisos de edición
- Los supervisores pueden abrir el Excel directamente desde OneDrive para ver todos los registros
- La app no requiere que los técnicos tengan cuenta Microsoft
- Solo el administrador necesita configurar las variables de entorno de Azure

