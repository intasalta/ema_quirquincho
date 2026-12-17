# Estación Meteorológica Automática — Quirquincho (Ganadera Valle de Anta S.A.)

Proyecto independiente listo para publicar en GitHub Pages con actualización automática desde la plataforma **Omixom** (`https://new.omixom.com`) mediante credenciales seguras en **GitHub Secrets**.

- **Estación:** Ganadera Valle de Anta — Quirquincho (`GVA Quirquincho`)
- **Ubicación:** Anta, Salta (`-25.280025`, `-63.880915`, Altitud `331 msnm`)
- **Código Omixom:** `30663`
- **Enlace Omixom:** https://new.omixom.com/station?s=30663

## Variables meteorológicas incluidas

- Temperatura del aire (media, máxima y mínima horaria, °C)
- Humedad relativa (%) y Punto de Rocío (°C)
- Sensación Térmica (Wind Chill) e Índice de Calor (calculados por esta plataforma)
- Presión atmosférica (hPa) y tendencia a 3 hs
- Velocidad media y ráfagas de viento (km/h) y dirección (°N / rumbo)
- Índices agropecuarios Omixom: **Delta T (°C)** e **ITH**
- Precipitación horaria (mm)
- **Evapotranspiración de Referencia diaria (ET₀, mm)** — **calculada por esta plataforma** (Hargreaves-Samani FAO-56, al no contar con sensor de radiación solar)

## Cómo proteger usuario y contraseña en GitHub (Secrets)

Las credenciales **no deben guardarse nunca** en el código ni subirse a GitHub.

1. Crear el repositorio en GitHub y subir el contenido completo de esta carpeta (`.env` está ignorado en `.gitignore`).
2. En el repositorio ir a **Settings → Secrets and variables → Actions → New repository secret** y crear estos **dos secretos**:
   - `OMIXOM_USERNAME` → tu correo de acceso a Omixom
   - `OMIXOM_PASSWORD` → tu contraseña de acceso a Omixom
3. En **Settings → Pages**, activar **Deploy from a branch** (`main` / `root`).
4. En **Settings → Actions → General → Workflow permissions**, marcar **Read and write permissions**.
5. El workflow `.github/workflows/actualizar_clima.yml` sincronizará los datos cada 30 minutos (`12,42 * * * *`) leyendo las credenciales de forma cifrada desde GitHub Secrets.

## Ejecución local

Copiar `.env.example` a `.env` (archivo ignorado por Git) con tus credenciales y ejecutar:

```bash
pip install pandas openpyxl reportlab
python actualizar_clima.py --days 3
# Para recuperar el historial completo desde la fecha de alta:
python actualizar_clima.py --backfill
```
