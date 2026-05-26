(() => {
    "use strict";

    const $ = (sel) => document.querySelector(sel);

    const formulario = $("#formulario");
    const btnGenerar = $("#btn-generar");
    const btnLimpiar = $("#btn-limpiar");
    const bannerError = $("#banner-error");
    const bannerOk = $("#banner-ok");
    const lista = $("#lista-reportes");
    const spinner = btnGenerar.querySelector(".spinner");
    const textoBtn = btnGenerar.querySelector(".texto");

    // Fecha por defecto = hoy.
    const inputFecha = formulario.querySelector('input[name="fecha"]');
    if (inputFecha && !inputFecha.value) {
        const hoy = new Date();
        const yyyy = hoy.getFullYear();
        const mm = String(hoy.getMonth() + 1).padStart(2, "0");
        const dd = String(hoy.getDate()).padStart(2, "0");
        inputFecha.value = `${yyyy}-${mm}-${dd}`;
    }

    function ocultarBanners() {
        bannerError.hidden = true;
        bannerError.textContent = "";
        bannerOk.hidden = true;
        bannerOk.textContent = "";
    }

    function mostrarError(msg) {
        bannerError.textContent = msg;
        bannerError.hidden = false;
        bannerOk.hidden = true;
        bannerError.scrollIntoView({ behavior: "smooth", block: "nearest" });
    }

    function mostrarOk(msg) {
        bannerOk.textContent = msg;
        bannerOk.hidden = false;
        bannerError.hidden = true;
    }

    function setGenerando(estado) {
        btnGenerar.disabled = estado;
        spinner.hidden = !estado;
        textoBtn.textContent = estado ? "Generando..." : "Generar PDF";
    }

    function recolectarDatos() {
        const datos = {};
        new FormData(formulario).forEach((valor, clave) => {
            datos[clave] = typeof valor === "string" ? valor.trim() : valor;
        });
        return datos;
    }

    async function cargarReportes() {
        try {
            const resp = await fetch("/reportes");
            if (!resp.ok) throw new Error("HTTP " + resp.status);
            const archivos = await resp.json();
            renderReportes(archivos);
        } catch (e) {
            // silencioso
        }
    }

    function fmtFecha(unix) {
        const d = new Date(unix * 1000);
        return d.toLocaleString("es-CL");
    }

    function fmtTamano(bytes) {
        if (bytes < 1024) return `${bytes} B`;
        if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
        return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
    }

    function renderReportes(archivos) {
        lista.innerHTML = "";
        if (!archivos.length) {
            const li = document.createElement("li");
            li.className = "vacio";
            li.textContent = "Aún no hay reportes.";
            lista.appendChild(li);
            return;
        }
        archivos.forEach((a) => {
            const li = document.createElement("li");
            const link = document.createElement("a");
            link.href = a.url;
            link.textContent = a.nombre;
            link.setAttribute("download", a.nombre);
            const meta = document.createElement("span");
            meta.className = "meta";
            meta.textContent = `${fmtFecha(a.modificado)} · ${fmtTamano(a.tamano)}`;
            li.appendChild(link);
            li.appendChild(meta);
            lista.appendChild(li);
        });
    }

    async function generar(e) {
        e.preventDefault();
        ocultarBanners();

        if (!formulario.checkValidity()) {
            formulario.reportValidity();
            return;
        }

        const datos = recolectarDatos();
        setGenerando(true);

        try {
            const resp = await fetch("/generar", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(datos),
            });

            if (!resp.ok) {
                let msg = `Error ${resp.status}`;
                try {
                    const j = await resp.json();
                    if (j.error) msg = j.error;
                } catch (_) {}
                throw new Error(msg);
            }

            const blob = await resp.blob();
            const cd = resp.headers.get("Content-Disposition") || "";
            const match = cd.match(/filename="?([^"]+)"?/i);
            const nombre = match ? match[1] : "Reporte_Dialisis.pdf";

            const a = document.createElement("a");
            const url = URL.createObjectURL(blob);
            a.href = url;
            a.download = nombre;
            document.body.appendChild(a);
            a.click();
            a.remove();
            URL.revokeObjectURL(url);

            mostrarOk(`PDF generado: ${nombre}`);
            await cargarReportes();
        } catch (err) {
            mostrarError(err.message || "Error desconocido al generar el PDF.");
        } finally {
            setGenerando(false);
        }
    }

    function limpiar() {
        formulario.reset();
        if (inputFecha) {
            const hoy = new Date();
            inputFecha.value = `${hoy.getFullYear()}-${String(hoy.getMonth() + 1).padStart(2, "0")}-${String(hoy.getDate()).padStart(2, "0")}`;
        }
        ocultarBanners();
        formulario.querySelector('input[name="carpeta"]').focus();
    }

    formulario.addEventListener("submit", generar);
    btnLimpiar.addEventListener("click", limpiar);

    // Enter en cualquier campo → submit.  Por defecto los <input> en un
    // <form> ya hacen submit con Enter, pero por si algún campo
    // (textarea futuro) se agrega:
    formulario.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && e.target.tagName !== "TEXTAREA" && e.target.tagName !== "BUTTON") {
            e.preventDefault();
            formulario.requestSubmit();
        }
    });

    // Ctrl+L → limpiar
    document.addEventListener("keydown", (e) => {
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "l") {
            e.preventDefault();
            limpiar();
        }
    });

    cargarReportes();
})();
