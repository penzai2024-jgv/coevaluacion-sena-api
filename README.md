# Coevaluación SENA – API Backend

API Flask que recibe los datos del formulario de coevaluación, llena el template
Excel original (`lista_de_chequeo_web_2026.xlsx`) con `openpyxl` y lo devuelve
para descarga — preservando 100% el formato institucional: logo, estilos, merges,
bordes y fórmulas.

---

## Despliegue en Render (paso a paso)

### 1. Crear repositorio en GitHub
1. Ve a github.com → **New repository**
2. Nombre: `coevaluacion-sena-api`
3. Visibilidad: **Public** (necesario para Render gratuito)
4. Sube todos estos archivos:
   - `app.py`
   - `requirements.txt`
   - `render.yaml`
   - `lista_de_chequeo_web_2026.xlsx`

### 2. Desplegar en Render
1. Ve a **render.com** → New → **Web Service**
2. Conecta tu repositorio GitHub
3. Render detecta `render.yaml` automáticamente
4. Clic en **Deploy** → espera ~2 minutos
5. Copia la URL que te asigna Render:
   ```
   https://coevaluacion-sena-api.onrender.com
   ```

### 3. Actualizar la URL en el HTML
Abre `coevaluacion_sena_web.html` y busca esta línea:
```js
const API_URL = 'https://coevaluacion-sena-api.onrender.com';
```
Reemplaza con la URL real de tu servicio en Render.

### 4. Subir el HTML a GitHub Pages o Netlify
- **Netlify Drop**: arrastra `coevaluacion_sena_web.html` a drop.netlify.com
- **GitHub Pages**: súbelo como `index.html` en un repo separado

---

## Endpoint

### POST /generar-excel

**Body JSON:**
```json
{
  "nomEvaluador":  "María García",
  "docEvaluador":  "1090512345",
  "nomEvaluado":   "Carlos Martínez",
  "docEvaluado":   "1090598765",
  "instructor":    "Juan Viveros",
  "ficha":         "3140092",
  "scores":        [5, 4, 5, 12, 18, 17, 16, 9],
  "observaciones": ["Obs 1", "Obs 2", "...", "Obs 8"],
  "obsGeneral":    "Observación general del proceso"
}
```

**Respuesta:** archivo `.xlsx` para descarga directa.

---

## Celdas que se llenan en el template

| Celda | Dato |
|-------|------|
| C9    | Fecha y hora de generación |
| G9    | Nombre del coevaluador |
| H9    | D.I. del coevaluador |
| C11   | Nombre del aprendiz evaluado |
| F11   | D.I. del evaluado |
| C14   | Nombre del instructor |
| E22–E29 | Puntajes logrados por criterio |
| F22–F29 | Observaciones por criterio |
| D35   | X si CUMPLE (≥90%) |
| D36   | X si NO CUMPLE (<90%) |
| C38   | Firma del instructor |
| F38   | Firma del coevaluador |
