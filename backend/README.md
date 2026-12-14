# Punke - Plataforma de E-Learning

Plataforma completa construida con HTML/CSS/JS vanilla + Google Apps Script como backend.

## Stack

- **Frontend:** HTML5, CSS3, JavaScript ES6+
- **Backend:** Google Apps Script
- **Base de datos:** Google Sheets
- **Hosting:** GitHub Pages (o cualquier hosting estático)

## Estructura del proyecto

punke/
├── index.html # Home + catálogo de cursos
├── auth.html # Login y registro
├── course.html # Página de venta del curso
├── learn.html # Aula virtual (4 módulos x 4 lecciones)
├── student.html # Panel estudiante
├── tutor.html # Panel tutor (sesiones, asistencia, cursos)
├── admin.html # Panel admin (pagos, certs, usuarios, cursos, asignaciones)
├── instructors.html # Listado de instructores
├── about.html # Sobre nosotros
├── help.html # Centro de ayuda
├── legal.html # Términos y privacidad
├── 404.html # Página no encontrada
└── backend/
└── Code.gs # Código del backend (deploy en Apps Script)


## Deployment paso a paso

### 1. Configurar el backend en Apps Script

1. Crea un Google Sheet nuevo → Extensiones → Apps Script
2. Pega el contenido de `backend/Code.gs`
3. Ejecuta la función `setup()` una vez → autoriza permisos
4. **Implementar** → **Nueva implementación** → **Aplicación web**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier persona**
5. Copia la URL del deployment

### 2. Configurar el frontend

En **cada archivo HTML**, reemplaza:

```javascript
const CONFIG = {
  LOGO_URL: "",                          // ← URL de tu logo (o "logo.png")
  API_URL: "https://script.google.com/macros/s/AKfycbxhy2wxeorygo_nyN4DbAiz31w9trgC1gWTHe2RSRNsBFIMQIjDlvgiHIXFL28tM5pTrA/exec"  // ← tu URL
};

# Subir a GitHub Pages

git init
git add .
git commit -m "Punke: versión completa"
git remote add origin https://
git push -u origin main