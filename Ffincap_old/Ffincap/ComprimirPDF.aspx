<%@ Page Language="vb" Async="true" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ComprimirPDF.aspx.vb" Inherits="Ffincap.ComprimirPDF" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <!-- PDF.js para las miniaturas (si no hay internet, descargue los 2 archivos y cambie las rutas) -->
    <script type="text/javascript" src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
    <script type="text/javascript">
        if (typeof pdfjsLib !== "undefined") {
            pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
        }
    </script>

    <style type="text/css">
        /* =====================================================
           Herramientas PDF - estilos (todo va dentro de .hp
           para no chocar con el tema general del sitio)
           ===================================================== */
        .hp {
            --hp-bg: #f3f5f9;
            --hp-surface: #ffffff;
            --hp-line: #dfe4ec;
            --hp-line-strong: #c3cbd8;
            --hp-text: #1c2433;
            --hp-muted: #5d6b82;
            --hp-accent: #1f5fd1;
            --hp-accent-dark: #174ba5;
            --hp-accent-soft: #e8f0fd;
            --hp-danger: #b42318;
            --hp-danger-soft: #fdecea;
            --hp-ok: #146c43;
            --hp-radius: 10px;
            font-family: "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif;
            color: var(--hp-text);
            max-width: 1040px;
            margin: 18px auto 40px;
            padding: 0 16px;
            box-sizing: border-box;
        }
        .hp *, .hp *::before, .hp *::after { box-sizing: border-box; }

        /* Encabezado */
        .hp .hp-head { margin: 0 0 18px; }
        .hp .hp-title { margin: 0; font-size: 24px; font-weight: 650; letter-spacing: -0.01em; color: var(--hp-text); }
        .hp .hp-sub { margin: 4px 0 0; font-size: 14px; color: var(--hp-muted); }

        /* Tarjeta principal */
        .hp .hp-card {
            background: var(--hp-surface);
            border: 1px solid var(--hp-line);
            border-radius: 14px;
            box-shadow: 0 1px 2px rgba(20, 30, 50, .04), 0 8px 24px rgba(20, 30, 50, .06);
            overflow: hidden;
        }

        /* Pestañas */
        .hp .hp-tabs {
            display: flex;
            gap: 4px;
            padding: 8px 10px 0;
            background: var(--hp-bg);
            border-bottom: 1px solid var(--hp-line);
            overflow-x: auto;
        }
        .hp .hp-tab {
            appearance: none;
            border: 1px solid transparent;
            border-bottom: none;
            background: transparent;
            color: var(--hp-muted);
            font: inherit;
            font-size: 14px;
            font-weight: 600;
            padding: 11px 18px;
            border-radius: 8px 8px 0 0;
            cursor: pointer;
            white-space: nowrap;
            transition: color .15s, background-color .15s;
        }
        .hp .hp-tab:hover { color: var(--hp-text); background: rgba(255,255,255,.6); }
        .hp .hp-tab.activa {
            color: var(--hp-accent);
            background: var(--hp-surface);
            border-color: var(--hp-line);
            margin-bottom: -1px;
            padding-bottom: 12px;
        }
        .hp .hp-tab:focus-visible { outline: 2px solid var(--hp-accent); outline-offset: -2px; }

        /* Paneles */
        .hp .hp-body { padding: 24px 28px 28px; }
        .hp .hp-panel { display: none; }
        .hp .hp-panel.activo { display: block; }
        .hp .hp-panel-title { margin: 0 0 4px; font-size: 17px; font-weight: 650; }
        .hp .hp-panel-desc { margin: 0 0 20px; font-size: 13.5px; color: var(--hp-muted); line-height: 1.5; max-width: 70ch; }

        /* Campos */
        .hp .hp-field { display: grid; grid-template-columns: 210px 1fr; gap: 6px 18px; align-items: start; margin-bottom: 16px; }
        .hp .hp-label { font-size: 13.5px; font-weight: 600; padding-top: 10px; color: var(--hp-text); }
        .hp .hp-label .req { color: var(--hp-danger); }
        .hp .hp-hint { grid-column: 2; font-size: 12.5px; color: var(--hp-muted); line-height: 1.45; margin-top: -2px; }

        .hp input[type="text"],
        .hp input[type="password"],
        .hp select {
            width: 100%;
            max-width: 520px;
            height: 40px;
            padding: 0 12px;
            font: inherit;
            font-size: 14px;
            color: var(--hp-text);
            background: #fff;
            border: 1px solid var(--hp-line-strong);
            border-radius: 8px;
            transition: border-color .15s, box-shadow .15s;
        }
        .hp input[type="text"]:focus,
        .hp input[type="password"]:focus,
        .hp select:focus {
            outline: none;
            border-color: var(--hp-accent);
            box-shadow: 0 0 0 3px var(--hp-accent-soft);
        }

        /* Selector de archivos con zona punteada */
        .hp input[type="file"] {
            width: 100%;
            padding: 18px 16px;
            font: inherit;
            font-size: 13.5px;
            color: var(--hp-muted);
            background: #fafbfd;
            border: 2px dashed var(--hp-line-strong);
            border-radius: var(--hp-radius);
            cursor: pointer;
            transition: border-color .15s, background-color .15s;
        }
        .hp input[type="file"]:hover { border-color: var(--hp-accent); background: var(--hp-accent-soft); }
        .hp input[type="file"]:focus-visible { outline: 2px solid var(--hp-accent); outline-offset: 2px; }
        .hp input[type="file"]::file-selector-button {
            margin-right: 14px;
            padding: 8px 16px;
            font: inherit;
            font-size: 13px;
            font-weight: 600;
            color: #fff;
            background: var(--hp-accent);
            border: none;
            border-radius: 6px;
            cursor: pointer;
            transition: background-color .15s;
        }
        .hp input[type="file"]::file-selector-button:hover { background: var(--hp-accent-dark); }

        /* Botones */
        .hp .hp-btn {
            appearance: none;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            gap: 6px;
            height: 40px;
            padding: 0 18px;
            font: inherit;
            font-size: 14px;
            font-weight: 600;
            line-height: 1;
            color: var(--hp-accent);
            background: #fff;
            border: 1px solid var(--hp-line-strong);
            border-radius: 8px;
            cursor: pointer;
            transition: background-color .15s, border-color .15s, color .15s;
        }
        .hp .hp-btn:hover { background: var(--hp-accent-soft); border-color: var(--hp-accent); }
        .hp .hp-btn:focus-visible { outline: 2px solid var(--hp-accent); outline-offset: 2px; }
        .hp .hp-btn.primario { color: #fff; background: var(--hp-accent); border-color: var(--hp-accent); }
        .hp .hp-btn.primario:hover { background: var(--hp-accent-dark); border-color: var(--hp-accent-dark); }
        .hp .hp-btn.neutro { color: var(--hp-muted); }
        .hp .hp-btn.neutro:hover { color: var(--hp-text); background: var(--hp-bg); border-color: var(--hp-line-strong); }

        .hp .hp-actions {
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
            margin-top: 24px;
            padding-top: 20px;
            border-top: 1px solid var(--hp-line);
        }

        /* Mensajes */
        .hp .hp-alert {
            display: none;
            margin: 0 0 18px;
            padding: 11px 14px;
            font-size: 13.5px;
            line-height: 1.45;
            color: var(--hp-danger);
            background: var(--hp-danger-soft);
            border: 1px solid #f3c2bd;
            border-left: 4px solid var(--hp-danger);
            border-radius: 8px;
        }
        .hp .hp-inline-error {
            display: block;
            margin-top: 6px;
            font-size: 12.5px;
            color: var(--hp-danger);
        }
        .hp .hp-server-msgs table { width: 100%; border-collapse: collapse; margin: 0 0 14px; }
        .hp .hp-server-msgs td { padding: 0; }

        /* Notas de ayuda */
        .hp .hp-note {
            margin: 6px 0 0;
            padding: 14px 16px;
            font-size: 13px;
            line-height: 1.6;
            color: var(--hp-muted);
            background: var(--hp-bg);
            border-radius: var(--hp-radius);
        }
        .hp .hp-note b { color: var(--hp-text); }

        /* Listas ordenables (unir / imágenes) */
        .hp .hp-list { list-style: none; counter-reset: item; margin: 14px 0 0; padding: 0; }
        .hp .hp-list:empty { display: none; }
        .hp .hp-list li {
            counter-increment: item;
            display: flex;
            align-items: center;
            gap: 8px;
            margin: 0 0 6px;
            padding: 8px 10px 8px 12px;
            font-size: 13.5px;
            color: var(--hp-text);
            background: #fff;
            border: 1px solid var(--hp-line);
            border-radius: 8px;
        }
        .hp .hp-list li::before {
            content: counter(item);
            flex: 0 0 24px;
            height: 24px;
            display: grid;
            place-items: center;
            font-size: 12px;
            font-weight: 650;
            color: var(--hp-accent);
            background: var(--hp-accent-soft);
            border-radius: 50%;
        }
        .hp .hp-list li span { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .hp .btnMini {
            appearance: none;
            width: 30px;
            height: 30px;
            padding: 0;
            font: inherit;
            font-size: 14px;
            color: var(--hp-muted);
            background: #fff;
            border: 1px solid var(--hp-line);
            border-radius: 6px;
            cursor: pointer;
            transition: background-color .15s, color .15s, border-color .15s;
        }
        .hp .btnMini:hover { color: var(--hp-accent); border-color: var(--hp-accent); background: var(--hp-accent-soft); }
        .hp .btnMini.quitar:hover { color: var(--hp-danger); border-color: var(--hp-danger); background: var(--hp-danger-soft); }

        /* Organizador visual de páginas */
        .hp .gridOrg {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(168px, 1fr));
            gap: 14px;
            margin: 12px 0 0;
            padding: 14px;
            min-height: 70px;
            background: var(--hp-bg);
            border: 1px solid var(--hp-line);
            border-radius: var(--hp-radius);
        }
        .hp .gridOrg:empty { display: none; }
        .hp .cardPag {
            padding: 8px;
            text-align: center;
            background: #fff;
            border: 1px solid var(--hp-line);
            border-radius: 8px;
            cursor: grab;
            transition: border-color .15s, box-shadow .15s, opacity .15s;
        }
        .hp .cardPag:hover { border-color: var(--hp-line-strong); box-shadow: 0 4px 12px rgba(20, 30, 50, .08); }
        .hp .cardPag img { display: block; max-width: 100%; min-height: 80px; margin: 0 auto; background: #eef1f6; border: 1px solid var(--hp-line); }
        .hp .cardPag.arrastrando { opacity: .35; cursor: grabbing; }
        .hp .cardPag.sobre { border-color: var(--hp-accent); box-shadow: 0 0 0 3px var(--hp-accent-soft); }
        .hp .etiquetaPag { margin: 8px 0 6px; font-size: 12px; color: var(--hp-muted); }
        .hp .etiquetaPag strong { color: var(--hp-text); font-size: 13px; }
        .hp .barraPag { display: flex; justify-content: center; gap: 4px; }
        .hp .infoOrg { margin: 12px 0 0; font-size: 13px; font-weight: 600; color: var(--hp-muted); }
        .hp .infoOrg:empty { display: none; }
        .hp .herramientasOrg { display: none; gap: 8px; margin-top: 14px; }

        .hp .hp-manual { display: none; margin-top: 14px; }

        /* Cargando */
        .loadingPanel {
            position: fixed;
            top: 0; left: 0;
            width: 100%; height: 100%;
            background-color: rgba(20, 30, 50, .55);
            backdrop-filter: blur(2px);
            z-index: 10000;
        }
        .loadingOverlay {
            position: absolute;
            top: 50%; left: 50%;
            transform: translate(-50%, -50%);
            padding: 28px 40px;
            text-align: center;
            font-family: "Segoe UI", system-ui, Arial, sans-serif;
            font-size: 15px;
            color: #1c2433;
            background: #fff;
            border-radius: 14px;
            box-shadow: 0 12px 40px rgba(0, 0, 0, .25);
        }
        .loadingOverlay p { margin: 14px 0 0; }
        .spinner {
            width: 44px; height: 44px;
            margin: auto;
            border: 5px solid #e3e8f0;
            border-top-color: #1f5fd1;
            border-radius: 50%;
            animation: spin 0.9s linear infinite;
        }
        @keyframes spin { to { transform: rotate(360deg); } }
        @media (prefers-reduced-motion: reduce) { .spinner { animation-duration: 3s; } }

        /* Móvil */
        @media (max-width: 720px) {
            .hp .hp-body { padding: 18px 16px 22px; }
            .hp .hp-field { grid-template-columns: 1fr; }
            .hp .hp-label { padding-top: 0; }
            .hp .hp-hint { grid-column: 1; }
            .hp .hp-btn { flex: 1 1 100%; }
        }
    </style>

    <script type="text/javascript">
        // ---------- Utilidades generales ----------
        var archivosSel = { fileUnir: [], fileImg: [] };

        function msgCliente(texto) {
            var e = document.getElementById("errCliente");
            e.innerText = texto;
            e.style.display = texto ? "block" : "none";
        }

        function mostrarTab(t) {
            var tabs = ["pdf", "unir", "organizar", "imagenes"];
            for (var i = 0; i < tabs.length; i++) {
                var activa = (tabs[i] === t);
                document.getElementById("tab-" + tabs[i]).className = "hp-panel" + (activa ? " activo" : "");
                document.getElementById("btntab-" + tabs[i]).className = "hp-tab" + (activa ? " activa" : "");
            }
            msgCliente("");
        }

        function extensionOk(nombre, exts) {
            var e = nombre.split('.').pop().toLowerCase();
            return exts.indexOf(e) >= 0;
        }

        // ---------- Validación del PDF individual (comprimir / quitar contraseña) ----------
        function validarArchivo() {
            var fileUploader = document.getElementById("<%= FileUploader.ClientID %>");
            var valido = true;
            errorArchIncor.style.display = "none";
            errorArchFalta.style.display = "none";
            if (fileUploader.files.length <= 0) {
                errorArchFalta.style.display = "block";
                valido = false;
            } else {
                var archivo = fileUploader.files[0];
                var extension = archivo.name.split('.').pop().toLowerCase();
                if (extension !== "pdf") {
                    errorArchIncor.style.display = "block";
                    fileUploader.value = "";
                    valido = false;
                }
            }
            return valido;
        };

        // ---------- Listas ordenables (unir PDFs / imágenes) ----------
        function alAgregar(inputId, listaId, exts) {
            var inp = document.getElementById(inputId);
            var lista = archivosSel[inputId];
            var rechazados = 0;
            for (var i = 0; i < inp.files.length; i++) {
                var f = inp.files[i];
                if (!extensionOk(f.name, exts)) { rechazados++; continue; }
                var dup = false;
                for (var j = 0; j < lista.length; j++) {
                    if (lista[j].name === f.name && lista[j].size === f.size && lista[j].lastModified === f.lastModified) { dup = true; break; }
                }
                if (!dup) lista.push(f);
            }
            msgCliente(rechazados > 0 ? "Se omitieron " + rechazados + " archivo(s) con formato no permitido." : "");
            sincronizar(inputId, listaId);
        }

        function crearBoton(texto, titulo, clase, accion) {
            var b = document.createElement("button");
            b.type = "button";
            b.innerText = texto;
            b.title = titulo;
            b.className = "btnMini" + (clase ? " " + clase : "");
            b.onclick = accion;
            return b;
        }

        function sincronizar(inputId, listaId) {
            var inp = document.getElementById(inputId);
            var lista = archivosSel[inputId];
            try {
                var dt = new DataTransfer();
                for (var i = 0; i < lista.length; i++) dt.items.add(lista[i]);
                inp.files = dt.files;
            } catch (e) { }
            var ol = document.getElementById(listaId);
            ol.innerHTML = "";
            for (var k = 0; k < lista.length; k++) {
                (function (idx) {
                    var li = document.createElement("li");
                    var span = document.createElement("span");
                    span.innerText = lista[idx].name + " (" + Math.round(lista[idx].size / 1024) + " KB)";
                    span.title = lista[idx].name;
                    li.appendChild(span);
                    li.appendChild(crearBoton("↑", "Subir", "", function () { mover(inputId, listaId, idx, -1); }));
                    li.appendChild(crearBoton("↓", "Bajar", "", function () { mover(inputId, listaId, idx, 1); }));
                    li.appendChild(crearBoton("✕", "Quitar de la lista", "quitar", function () { quitarArchivo(inputId, listaId, idx); }));
                    ol.appendChild(li);
                })(k);
            }
        }

        function mover(inputId, listaId, i, d) {
            var lista = archivosSel[inputId];
            var j = i + d;
            if (j < 0 || j >= lista.length) return;
            var tmp = lista[i]; lista[i] = lista[j]; lista[j] = tmp;
            sincronizar(inputId, listaId);
        }

        function quitarArchivo(inputId, listaId, i) {
            archivosSel[inputId].splice(i, 1);
            sincronizar(inputId, listaId);
        }

        function limpiarLista(inputId, listaId) {
            archivosSel[inputId] = [];
            document.getElementById(inputId).value = "";
            sincronizar(inputId, listaId);
        }

        // ---------- Organizar páginas (vista previa visual) ----------
        var pdfOrg = { doc: null, total: 0, orden: [], thumbs: {}, token: 0, arrastrando: null };

        function reiniciarOrg() {
            pdfOrg.token++;
            pdfOrg.doc = null;
            pdfOrg.total = 0;
            pdfOrg.orden = [];
            pdfOrg.thumbs = {};
            pdfOrg.arrastrando = null;
            document.getElementById("gridOrg").innerHTML = "";
            document.getElementById("infoOrg").innerText = "";
            document.getElementById("herramientasOrg").style.display = "none";
            document.getElementById("txtOrden").value = "";
        }

        function mostrarManualOrg(mostrar) {
            document.getElementById("ordenManual").style.display = mostrar ? "block" : "none";
        }

        async function cargarOrg() {
            msgCliente("");
            reiniciarOrg();
            mostrarManualOrg(false);

            var inp = document.getElementById("fileOrg");
            if (inp.files.length === 0) return;
            var archivo = inp.files[0];
            if (!extensionOk(archivo.name, ["pdf"])) {
                msgCliente("Solo se permiten archivos PDF.");
                inp.value = "";
                return;
            }
            if (typeof pdfjsLib === "undefined") {
                msgCliente("No se pudo cargar el visor de páginas. Escriba el orden manualmente.");
                mostrarManualOrg(true);
                return;
            }

            var miToken = pdfOrg.token;
            document.getElementById("infoOrg").innerText = "Cargando páginas...";
            try {
                var datos = await archivo.arrayBuffer();
                var clave = document.getElementById("txtClaveOrg").value;
                var tarea = pdfjsLib.getDocument({ data: datos, password: clave });
                var doc = await tarea.promise;
                if (miToken !== pdfOrg.token) return;

                pdfOrg.doc = doc;
                pdfOrg.total = doc.numPages;
                for (var n = 1; n <= doc.numPages; n++) pdfOrg.orden.push(n);
                document.getElementById("herramientasOrg").style.display = "flex";
                pintarOrg();

                for (var p = 1; p <= doc.numPages; p++) {
                    if (miToken !== pdfOrg.token) return;
                    await generarMiniatura(doc, p, miToken);
                }
            } catch (e) {
                if (miToken !== pdfOrg.token) return;
                document.getElementById("infoOrg").innerText = "";
                if (e && e.name === "PasswordException") {
                    msgCliente(e.code === 2
                        ? "La contraseña es incorrecta. Escríbala de nuevo y pulse \"Cargar páginas\"."
                        : "El PDF tiene contraseña. Escríbala en el campo y pulse \"Cargar páginas\".");
                } else {
                    msgCliente("No se pudo leer el PDF para mostrar las páginas. Puede escribir el orden manualmente.");
                    mostrarManualOrg(true);
                }
            }
        }

        async function generarMiniatura(doc, n, miToken) {
            var page = await doc.getPage(n);
            var vp0 = page.getViewport({ scale: 1 });
            var escala = 150 / vp0.width;
            var vp = page.getViewport({ scale: escala });
            var canvas = document.createElement("canvas");
            canvas.width = Math.floor(vp.width);
            canvas.height = Math.floor(vp.height);
            await page.render({ canvasContext: canvas.getContext("2d"), viewport: vp }).promise;
            if (miToken !== pdfOrg.token) return;
            var url = canvas.toDataURL("image/jpeg", 0.7);
            pdfOrg.thumbs[n] = url;
            var imgs = document.querySelectorAll("#gridOrg img[data-pag='" + n + "']");
            for (var i = 0; i < imgs.length; i++) imgs[i].src = url;
            page.cleanup();
        }

        function pintarOrg() {
            var cont = document.getElementById("gridOrg");
            cont.innerHTML = "";
            var orden = pdfOrg.orden;

            for (var k = 0; k < orden.length; k++) {
                (function (idx) {
                    var num = orden[idx];
                    var card = document.createElement("div");
                    card.className = "cardPag";
                    card.draggable = true;

                    card.ondragstart = function (e) {
                        pdfOrg.arrastrando = idx;
                        card.className = "cardPag arrastrando";
                        try { e.dataTransfer.setData("text/plain", String(idx)); } catch (x) { }
                    };
                    card.ondragend = function () { card.className = "cardPag"; };
                    card.ondragover = function (e) { e.preventDefault(); card.className = "cardPag sobre"; };
                    card.ondragleave = function () { card.className = "cardPag"; };
                    card.ondrop = function (e) {
                        e.preventDefault();
                        var desde = pdfOrg.arrastrando;
                        pdfOrg.arrastrando = null;
                        if (desde === null || desde === idx) { pintarOrg(); return; }
                        var v = orden.splice(desde, 1)[0];
                        orden.splice(idx, 0, v);
                        pintarOrg();
                    };

                    var img = document.createElement("img");
                    img.setAttribute("data-pag", num);
                    img.draggable = false;
                    if (pdfOrg.thumbs[num]) img.src = pdfOrg.thumbs[num];
                    img.alt = "Página " + num;
                    card.appendChild(img);

                    var lbl = document.createElement("div");
                    lbl.className = "etiquetaPag";
                    lbl.innerHTML = "<strong>" + (idx + 1) + "</strong> &nbsp;(original: pág. " + num + ")";
                    card.appendChild(lbl);

                    var barra = document.createElement("div");
                    barra.className = "barraPag";
                    barra.appendChild(crearBotonPag("◀", "Mover a la izquierda", "", function () { moverPag(idx, -1); }));
                    barra.appendChild(crearBotonPag("▶", "Mover a la derecha", "", function () { moverPag(idx, 1); }));
                    barra.appendChild(crearBotonPag("⧉", "Duplicar página", "", function () { orden.splice(idx + 1, 0, num); pintarOrg(); }));
                    barra.appendChild(crearBotonPag("✕", "Eliminar página", "quitar", function () { orden.splice(idx, 1); pintarOrg(); }));
                    card.appendChild(barra);

                    cont.appendChild(card);
                })(k);
            }

            var info = "Páginas en el resultado: " + orden.length + " de " + pdfOrg.total + " originales.";
            if (orden.length === 0) info = "No hay páginas. Pulse \"Restablecer orden\" para recuperarlas.";
            document.getElementById("infoOrg").innerText = info;
            sincronizarOrden();
        }

        function crearBotonPag(texto, titulo, clase, accion) {
            var b = document.createElement("button");
            b.type = "button";
            b.innerText = texto;
            b.title = titulo;
            b.className = "btnMini" + (clase ? " " + clase : "");
            b.onclick = accion;
            return b;
        }

        function moverPag(i, d) {
            var o = pdfOrg.orden;
            var j = i + d;
            if (j < 0 || j >= o.length) return;
            var tmp = o[i]; o[i] = o[j]; o[j] = tmp;
            pintarOrg();
        }

        function restablecerOrg() {
            pdfOrg.orden = [];
            for (var n = 1; n <= pdfOrg.total; n++) pdfOrg.orden.push(n);
            pintarOrg();
        }

        function invertirOrg() {
            pdfOrg.orden.reverse();
            pintarOrg();
        }

        // Convierte [1,2,3,7,5] en "1-3,7,5" para el servidor
        function sincronizarOrden() {
            var o = pdfOrg.orden;
            var partes = [];
            var i = 0;
            while (i < o.length) {
                var j = i;
                while (j + 1 < o.length && o[j + 1] === o[j] + 1) j++;
                partes.push(j > i ? o[i] + "-" + o[j] : String(o[i]));
                i = j + 1;
            }
            document.getElementById("txtOrden").value = partes.join(",");
        }


        function validar(accion) {
            msgCliente("");
            if (accion === "quitar" || accion === "comprimir" || accion === "quitarcomprimir") {
                if (!validarArchivo()) return false;
                if (accion !== "comprimir" && document.getElementById("txtClavePdf").value === "") {
                    msgCliente("Escriba la contraseña del PDF.");
                    return false;
                }
            } else if (accion === "unir") {
                if (archivosSel.fileUnir.length < 2) {
                    msgCliente("Seleccione al menos 2 archivos PDF para unir.");
                    return false;
                }
            } else if (accion === "organizar") {
                var f = document.getElementById("fileOrg");
                if (f.files.length === 0) { msgCliente("Seleccione el PDF a reorganizar."); return false; }
                if (!extensionOk(f.files[0].name, ["pdf"])) { msgCliente("Solo se permiten archivos PDF."); f.value = ""; return false; }

                if (pdfOrg.doc !== null) {
   
                    if (pdfOrg.orden.length === 0) { msgCliente("No hay páginas en el resultado. Pulse \"Restablecer orden\"."); return false; }
                    sincronizarOrden();
                } else {
        
                    var orden = document.getElementById("txtOrden").value;
                    if (orden.replace(/\s/g, "") === "") {
                        msgCliente("Pulse \"Cargar páginas\" para ver las hojas, o escriba el orden. Ejemplo: 3,1,2,5-8");
                        mostrarManualOrg(true);
                        return false;
                    }
                    if (!/^[0-9,;\s\-]+$/.test(orden)) { msgCliente("El orden solo admite números, comas y guiones. Ejemplo: 3,1,2,5-8"); return false; }
                }
            } else if (accion === "imagenes") {
                if (archivosSel.fileImg.length < 1) {
                    msgCliente("Seleccione al menos una imagen.");
                    return false;
                }
            }
            mostrarCarga();
            return true;
        }

        function mostrarCarga() {
            document.getElementById('<%= pnlLoading.ClientID %>').style.display = 'block';
        }
    </script>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="hp">

        <div class="hp-head">
            <h2 class="hp-title">Herramientas PDF</h2>
           
        </div>

        <!-- Mensajes del servidor -->
        <div class="hp-server-msgs">
            <table>
                <tr>
                    <td>
                        <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/>
                        <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false"/>
                    </td>
                </tr>
                <tr>
                    <td>
                        <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td>
                        <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                    </td>
                </tr>
            </table>
        </div>

        <asp:Panel ID="pnlContenido" runat="server">
            <div class="hp-card">

                <!-- Pestañas -->
                <div class="hp-tabs" role="tablist">
                    <button type="button" id="btntab-pdf" class="hp-tab activa" role="tab" onclick="mostrarTab('pdf')">Comprimir / Quitar contraseña</button>
                    <button type="button" id="btntab-unir" class="hp-tab" role="tab" onclick="mostrarTab('unir')">Unir PDFs</button>
                    <button type="button" id="btntab-organizar" class="hp-tab" role="tab" onclick="mostrarTab('organizar')">Organizar páginas</button>
                    <button type="button" id="btntab-imagenes" class="hp-tab" role="tab" onclick="mostrarTab('imagenes')">Imagen a PDF</button>
                </div>

                <table id="tblExcepcion" runat="server" style="width:100%; border-collapse:collapse;">
                    <tr>
                        <td style="padding:0;">
                            <div class="hp-body">

                                <div id="errCliente" class="hp-alert" role="alert"></div>

                                <!-- ===== 1. COMPRIMIR / QUITAR CONTRASEÑA ===== -->
                                <div id="tab-pdf" class="hp-panel activo">
                                    <h3 class="hp-panel-title">Comprimir o desbloquear un PDF</h3>
                                    <p class="hp-panel-desc">Elija un archivo y la acción que necesita. Si el PDF tiene contraseña, escríbala para poder quitarla.</p>

                                    <div class="hp-field">
                                        <div class="hp-label">
                                            <asp:Label ID="lblAfp" runat="server" Text="Archivo PDF: *" />
                                        </div>
                                        <div>
                                            <asp:FileUpload ID="FileUploader" runat="server" accept=".pdf,application/pdf" onchange="validarArchivo()" />
                                            <asp:Label Id="errorArchIncor" runat="server" CssClass="hp-inline-error" ClientIDMode="Static" Text="Solo se permiten archivos PDF (.pdf)" style="display: none;" />
                                            <asp:Label Id="errorArchFalta" runat="server" CssClass="hp-inline-error" ClientIDMode="Static" Text="El archivo PDF es obligatorio" style="display: none;" />
                                        </div>
                                    </div>

                                    <div class="hp-field">
                                        <label class="hp-label" for="txtClavePdf">Contraseña del PDF</label>
                                        <div>
                                            <input type="password" id="txtClavePdf" name="txtClavePdf" autocomplete="off" />
                                        </div>
                                        <div class="hp-hint">Solo si el archivo tiene clave. Es obligatoria para quitar la contraseña.</div>
                                    </div>

                                    <div class="hp-field">
                                        <label class="hp-label" for="nivelCompresion">Nivel de compresión</label>
                                        <div>
                                            <select id="nivelCompresion" name="nivelCompresion">
                                                <option value="normal">Normal (sin pérdida visible)</option>
                                                <option value="alta">Alta (imágenes a 150 dpi)</option>
                                                <option value="maxima">Máxima (menor tamaño, imágenes a 72 dpi)</option>
                                            </select>
                                        </div>
                                    </div>

                                    <div class="hp-note">
                                        <b>Comprimir:</b> reduce el tamaño sin perder calidad visible (no usa la contraseña).<br />
                                        <b>Quitar contraseña:</b> deja el PDF sin clave sin reducir la resolución de las imágenes.<br />
                                        <b>Quitar contraseña y comprimir:</b> hace ambas cosas a la vez.
                                    </div>

                                    <div class="hp-actions">
                                        <button type="submit" name="accion" value="comprimir" class="hp-btn primario" onclick="return validar('comprimir');">Comprimir</button>
                                        <button type="submit" name="accion" value="quitar" class="hp-btn" onclick="return validar('quitar');">Quitar contraseña</button>
                                        <button type="submit" name="accion" value="quitarcomprimir" class="hp-btn" onclick="return validar('quitarcomprimir');">Quitar contraseña y comprimir</button>
                                    </div>
                                </div>

                                <!-- ===== 2. UNIR PDFs ===== -->
                                <div id="tab-unir" class="hp-panel">
                                    <h3 class="hp-panel-title">Unir varios PDFs en uno</h3>
                                    <p class="hp-panel-desc">Se unirán en el orden de la lista. Use ↑ ↓ para cambiarlo. Los PDFs con contraseña deben desbloquearse antes con "Quitar contraseña".</p>

                                    <div class="hp-field">
                                        <label class="hp-label" for="fileUnir">PDFs a unir <span class="req">*</span></label>
                                        <div>
                                            <input type="file" id="fileUnir" name="fileUnir" multiple="multiple" accept=".pdf,application/pdf"
                                                   onchange="alAgregar('fileUnir','lstUnir',['pdf'])" />
                                            <div class="hp-hint" style="margin-top:6px;">Puede seleccionar varios archivos, también en varias veces.</div>
                                            <ol id="lstUnir" class="hp-list"></ol>
                                        </div>
                                    </div>

                                    <div class="hp-actions">
                                        <button type="submit" name="accion" value="unir" class="hp-btn primario" onclick="return validar('unir');">Unir PDFs</button>
                                        <button type="button" class="hp-btn neutro" onclick="limpiarLista('fileUnir','lstUnir')">Limpiar lista</button>
                                    </div>
                                </div>

                                <!-- ===== 3. ORGANIZAR PÁGINAS (visual) ===== -->
                                <div id="tab-organizar" class="hp-panel">
                                    <h3 class="hp-panel-title">Organizar las páginas de un PDF</h3>
                                    <p class="hp-panel-desc">Al elegir el PDF se muestran todas sus hojas. Arrástrelas para cambiar el orden, o use los botones de cada hoja: ◀ ▶ mover, ⧉ duplicar, ✕ eliminar. El resultado tendrá las hojas tal como queden en pantalla.</p>

                                    <div class="hp-field">
                                        <label class="hp-label" for="fileOrg">Archivo PDF <span class="req">*</span></label>
                                        <div>
                                            <input type="file" id="fileOrg" name="fileOrg" accept=".pdf,application/pdf" onchange="cargarOrg()" />
                                        </div>
                                    </div>

                                    <div class="hp-field">
                                        <label class="hp-label" for="txtClaveOrg">Contraseña (si tiene)</label>
                                        <div style="display:flex; gap:10px; flex-wrap:wrap; align-items:center;">
                                            <input type="password" id="txtClaveOrg" name="txtClaveOrg" autocomplete="off" style="max-width:300px;" />
                                            <button type="button" class="hp-btn" onclick="cargarOrg()">Cargar páginas</button>
                                        </div>
                                    </div>

                                    <div id="herramientasOrg" class="herramientasOrg">
                                        <button type="button" class="hp-btn neutro" onclick="restablecerOrg()">Restablecer orden</button>
                                        <button type="button" class="hp-btn neutro" onclick="invertirOrg()">Invertir orden</button>
                                    </div>
                                    <div id="infoOrg" class="infoOrg"></div>
                                    <div id="gridOrg" class="gridOrg"></div>

                                    <!-- Orden que se envía al servidor (visible solo si el visor no está disponible) -->
                                    <div id="ordenManual" class="hp-manual">
                                        <div class="hp-field" style="margin-bottom:0;">
                                            <label class="hp-label" for="txtOrden">Nuevo orden de páginas</label>
                                            <div>
                                                <input type="text" id="txtOrden" name="txtOrden" placeholder="Ejemplo: 3,1,2,5-8" autocomplete="off" />
                                            </div>
                                            <div class="hp-hint">Use guion para rangos (5-8) y rangos invertidos (8-5). Las páginas que no escriba se eliminan.</div>
                                        </div>
                                    </div>

                                    <div class="hp-actions">
                                        <button type="submit" name="accion" value="organizar" class="hp-btn primario" onclick="return validar('organizar');">Organizar páginas</button>
                                    </div>
                                </div>

                                <!-- ===== 4. IMAGEN A PDF ===== -->
                                <div id="tab-imagenes" class="hp-panel">
                                    <h3 class="hp-panel-title">Convertir imágenes a PDF</h3>
                                    <p class="hp-panel-desc">Cada imagen será una página, en el orden de la lista (use ↑ ↓ para cambiarlo). Formatos: JPG, PNG, BMP, GIF y TIFF. Los JPG se incrustan tal cual, sin recomprimir.</p>

                                    <div class="hp-field">
                                        <label class="hp-label" for="fileImg">Imágenes <span class="req">*</span></label>
                                        <div>
                                            <input type="file" id="fileImg" name="fileImg" multiple="multiple" accept=".jpg,.jpeg,.png,.bmp,.gif,.tif,.tiff,image/*"
                                                   onchange="alAgregar('fileImg','lstImg',['jpg','jpeg','png','bmp','gif','tif','tiff'])" />
                                            <ol id="lstImg" class="hp-list"></ol>
                                        </div>
                                    </div>

                                    <div class="hp-field">
                                        <label class="hp-label" for="tamPagina">Tamaño de página</label>
                                        <div>
                                            <select id="tamPagina" name="tamPagina">
                                                <option value="a4">A4 (la imagen se ajusta a la hoja)</option>
                                                <option value="original">Tamaño original de la imagen</option>
                                            </select>
                                        </div>
                                    </div>

                                    <div class="hp-actions">
                                        <button type="submit" name="accion" value="imagenes" class="hp-btn primario" onclick="return validar('imagenes');">Convertir a PDF</button>
                                        <button type="button" class="hp-btn neutro" onclick="limpiarLista('fileImg','lstImg')">Limpiar lista</button>
                                    </div>
                                </div>

                            </div>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding:0 28px 24px; text-align:center;">
                            <asp:Button ID="btnDescargarExcel" runat="server" Text="Descargar resultado"
                                CssClass="hp-btn primario" Visible="false" />
                        </td>
                    </tr>
                </table>
            </div>

            <asp:Panel ID="pnlLoading" runat="server" CssClass="loadingPanel" Style="display:none;">
                <div class="loadingOverlay">
                    <div class="spinner"></div>
                    <p>Procesando, por favor espere...</p>
                </div>
            </asp:Panel>

        </asp:Panel>
    </div>
</asp:Content>
