# QR_Congresos — Gestor de Invitaciones y Códigos QR

Aplicación de escritorio en Python para generar acreditaciones con código QR único y enviar invitaciones personalizadas por correo para congresos y eventos.

> **Categoría:** Automatización de Eventos · Escritorio Windows  
> **Stack principal:** Python 3 · Generación QR · Email / JSON · PyInstaller  
> **Autor:** Daniel San Miguel López  
> **Portfolio:** https://danielsanmiguel.vercel.app

---

## 1. Funcionalidades principales

1. **Acreditación automatizada para eventos:**
   - Generación de códigos QR individuales y envío de invitaciones con plantilla configurable (`plantilla_email.json`).
   - Empaquetado listo para distribución en Windows (`CongresoSG1.1.spec`).

---

## 2. Arquitectura del repositorio

```text
QR_Congresos/
├── .gitignore
├── CongresoSG1.1.spec
├── Congresos.py
└── plantilla_email.json
```

---

## 3. Puesta en marcha

```bash
# Clonar el repositorio
git clone https://github.com/Dvni9/QR_Congresos.git
cd QR_Congresos

# Ejecutar
python Congresos.py
```

### Compilación de ejecutable

```bash
pyinstaller CongresoSG1.1.spec
```

---

## 4. Tecnologías utilizadas

| Capa | Tecnología | Uso |
|---|---|---|
| Lenguaje | Python 3 | Generación QR y envíos |
| Plantillas | JSON | Personalización de correos |
| Empaquetado | PyInstaller | Ejecutable standalone |
