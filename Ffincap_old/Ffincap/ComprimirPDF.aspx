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
                document.getElementById("tab-" + tabs[i]).style.display = (tabs[i] === t) ? "block" : "none";
                document.getElementById("btntab-" + tabs[i]).style.opacity = (tabs[i] === t) ? "1" : "0.55";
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

        function crearBoton(texto, accion) {
            var b = document.createElement("button");
            b.type = "button";
            b.innerText = texto;
            b.style.marginLeft = "4px";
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
                    li.style.margin = "3px 0";
                    var span = document.createElement("span");
                    span.innerText = lista[idx].name + " (" + Math.round(lista[idx].size / 1024) + " KB)";
                    li.appendChild(span);
                    li.appendChild(crearBoton("↑", function () { mover(inputId, listaId, idx, -1); }));
                    li.appendChild(crearBoton("↓", function () { mover(inputId, listaId, idx, 1); }));
                    li.appendChild(crearBoton("✕", function () { quitarArchivo(inputId, listaId, idx); }));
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
                document.getElementById("herramientasOrg").style.display = "block";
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
                    lbl.innerText = (idx + 1) + "  (pág. original " + num + ")";
                    card.appendChild(lbl);

                    var barra = document.createElement("div");
                    barra.appendChild(crearBotonPag("◀", "Mover a la izquierda", function () { moverPag(idx, -1); }));
                    barra.appendChild(crearBotonPag("▶", "Mover a la derecha", function () { moverPag(idx, 1); }));
                    barra.appendChild(crearBotonPag("⧉", "Duplicar página", function () { orden.splice(idx + 1, 0, num); pintarOrg(); }));
                    barra.appendChild(crearBotonPag("✕", "Eliminar página", function () { orden.splice(idx, 1); pintarOrg(); }));
                    card.appendChild(barra);

                    cont.appendChild(card);
                })(k);
            }

            var info = "Páginas en el resultado: " + orden.length + " de " + pdfOrg.total + " originales.";
            if (orden.length === 0) info = "No hay páginas. Pulse \"Restablecer orden\" para recuperarlas.";
            document.getElementById("infoOrg").innerText = info;
            sincronizarOrden();
        }

        function crearBotonPag(texto, titulo, accion) {
            var b = document.createElement("button");
            b.type = "button";
            b.innerText = texto;
            b.title = titulo;
            b.style.margin = "2px";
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

        // ---------- Validación por acción ----------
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
                    // Modo visual: el orden sale de las miniaturas
                    if (pdfOrg.orden.length === 0) { msgCliente("No hay páginas en el resultado. Pulse \"Restablecer orden\"."); return false; }
                    sincronizarOrden();
                } else {
                    // Modo manual (si no cargó el visor o el PDF aún no se ha cargado)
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
    </script>
    <style type="text/css">
        .loadingPanel {
            position: fixed;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            background-color: rgba(0,0,0,0.5);
            z-index: 10000;
        }
        .loadingOverlay {
            position: absolute;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%);
            text-align: center;
            color: white;
        }
        .spinner {
            border: 8px solid #f3f3f3;
            border-top: 8px solid #3498db;
            border-radius: 50%;
            width: 60px;
            height: 60px;
            margin: auto;
            animation: spin 1s linear infinite;
        }
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        .panelPdf { display: none; padding: 5px 15px; }
        #tab-pdf { display: block; }
        .ayudaPdf { font-size: 12px; color: #555; margin: 6px 0; }
        .listaOrden { margin: 8px 0 8px 20px; }

        /* Organizador visual de páginas */
        .gridOrg { display: flex; flex-wrap: wrap; gap: 12px; margin: 10px 0; padding: 10px; background: #f5f5f5; border: 1px solid #ddd; min-height: 60px; }
        .cardPag { width: 160px; background: #fff; border: 1px solid #bbb; border-radius: 4px; padding: 6px; text-align: center; cursor: move; box-sizing: border-box; }
        .cardPag img { max-width: 100%; min-height: 60px; border: 1px solid #ddd; background: #eee; display: block; margin: 0 auto; }
        .cardPag.arrastrando { opacity: 0.35; }
        .cardPag.sobre { outline: 2px dashed #3498db; }
        .etiquetaPag { font-size: 11px; color: #444; margin: 4px 0; }
        .infoOrg { font-size: 12px; font-weight: bold; color: #333; margin: 6px 0; }
    </style>
    <script type="text/javascript">
        function mostrarCarga() {
            document.getElementById('<%= pnlLoading.ClientID %>').style.display = 'block';
        }
    </script>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table style="width:90%; margin-top:10px; margin-left:auto; margin-right:auto;">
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
    <asp:Panel ID="pnlContenido" runat="server">
        <div class="cajaOpaca">
            <div class="fila-completa" id="titulo-caja">
                <h2 class="titulo-form">HERRAMIENTAS PDF</h2>
            </div>
            <table id="tblExcepcion" runat="server" width="100%">
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="text-align:center;">
                        <button type="button" id="btntab-pdf" class="miBoton btnRegistrar" onclick="mostrarTab('pdf')">Comprimir / Quitar contraseña</button>
                        <button type="button" id="btntab-unir" class="miBoton btnRegistrar" onclick="mostrarTab('unir')" style="opacity:0.55;">Unir PDFs</button>
                        <button type="button" id="btntab-organizar" class="miBoton btnRegistrar" onclick="mostrarTab('organizar')" style="opacity:0.55;">Organizar páginas</button>
                        <button type="button" id="btntab-imagenes" class="miBoton btnRegistrar" onclick="mostrarTab('imagenes')" style="opacity:0.55;">Imagen a PDF</button>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td>
                        <div id="errCliente" class="mensajeError" style="display:none;"></div>

                        <!-- ===== 1. COMPRIMIR / QUITAR CONTRASEÑA ===== -->
                        <div id="tab-pdf" class="panelPdf">
                            <table width="100%">
                                <tr>
                                    <td class="primeraColumna">
                                        <asp:Label ID="lblAfp" runat="server" Text="Archivo PDF: *" CssClass="fijoLabel"/>
                                    </td>
                                    <td>
                                        <asp:FileUpload ID="FileUploader" runat="server" CssClass="textBoxDatosIngreso" Width="98%" accept=".pdf,application/pdf" onchange="validarArchivo()" />
                                    </td>
                                </tr>
                                <tr>
                                    <td class="primeraColumna"></td>
                                    <td>
                                        <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="Solo se permiten archivos PDF (.pdf)" style="display: none;" />
                                        <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="El archivo PDF es obligatorio" style="display: none;" />
                                    </td>
                                </tr>
                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">Contraseña del PDF (si tiene):</span></td>
                                    <td>
                                        <input type="password" id="txtClavePdf" name="txtClavePdf" class="textBoxDatosIngreso" style="width:98%;" autocomplete="off" />
                                    </td>
                                </tr>

                                                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">Nivel de compresión:</span></td>
                                    <td>
                                        <select id="nivelCompresion" name="nivelCompresion" class="textBoxDatosIngreso">
                                            <option value="normal">Normal (sin pérdida visible)</option>
                                            <option value="alta">Alta (imágenes a 150 dpi)</option>
                                            <option value="maxima">Máxima (menor tamaño, imágenes a 72 dpi)</option>
                                        </select>
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" class="ayudaPdf">
                                        <b>Comprimir:</b> reduce el tamaño sin perder calidad visible (no usa la contraseña).<br />
                                        <b>Quitar contraseña:</b> deja el PDF sin clave sin reducir la resolución de las imágenes.<br />
                                        <b>Quitar contraseña y comprimir:</b> hace ambas cosas a la vez.
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" style="text-align:center;">
                                        <button type="submit" name="accion" value="comprimir" class="miBoton btnRegistrar" onclick="return validar('comprimir');">Comprimir</button>
                                        <button type="submit" name="accion" value="quitar" class="miBoton btnRegistrar" onclick="return validar('quitar');">Quitar contraseña</button>
                                        <button type="submit" name="accion" value="quitarcomprimir" class="miBoton btnRegistrar" onclick="return validar('quitarcomprimir');">Quitar contraseña y comprimir</button>
                                    </td>
                                </tr>
                            </table>
                        </div>

                        <!-- ===== 2. UNIR PDFs ===== -->
                        <div id="tab-unir" class="panelPdf">
                            <table width="100%">
                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">PDFs a unir: *</span></td>
                                    <td>
                                        <input type="file" id="fileUnir" name="fileUnir" multiple="multiple" accept=".pdf,application/pdf" class="textBoxDatosIngreso" style="width:98%;"
                                               onchange="alAgregar('fileUnir','lstUnir',['pdf'])" />
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" class="ayudaPdf">
                                        Puede seleccionar varios archivos (también en varias veces). Se unirán en el orden de la lista; use ↑ ↓ para cambiarlo.
                                        Los PDFs con contraseña deben desbloquearse antes con "Quitar contraseña".
                                        <ol id="lstUnir" class="listaOrden"></ol>
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" style="text-align:center;">
                                        <button type="button" class="miBoton btnRegistrar" onclick="limpiarLista('fileUnir','lstUnir')">Limpiar lista</button>
                                        <button type="submit" name="accion" value="unir" class="miBoton btnRegistrar" onclick="return validar('unir');">Unir PDFs</button>
                                    </td>
                                </tr>
                            </table>
                        </div>

                        <!-- ===== 3. ORGANIZAR PÁGINAS (visual) ===== -->
                        <div id="tab-organizar" class="panelPdf">
                            <table width="100%">
                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">Archivo PDF: *</span></td>
                                    <td>
                                        <input type="file" id="fileOrg" name="fileOrg" accept=".pdf,application/pdf" class="textBoxDatosIngreso" style="width:98%;"
                                               onchange="cargarOrg()" />
                                    </td>
                                </tr>
                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">Contraseña (si tiene):</span></td>
                                    <td>
                                        <input type="password" id="txtClaveOrg" name="txtClaveOrg" class="textBoxDatosIngreso" style="width:70%;" autocomplete="off" />
                                        <button type="button" class="miBoton btnRegistrar" onclick="cargarOrg()">Cargar páginas</button>
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" class="ayudaPdf">
                                        Al elegir el PDF se muestran todas sus hojas. <b>Arrástrelas</b> para cambiar el orden, o use los botones de cada hoja:
                                        ◀ ▶ mover, ⧉ duplicar, ✕ eliminar. El resultado tendrá las hojas tal como queden en pantalla.
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2">
                                        <div id="herramientasOrg" style="display:none;">
                                            <button type="button" class="miBoton btnRegistrar" onclick="restablecerOrg()">Restablecer orden</button>
                                            <button type="button" class="miBoton btnRegistrar" onclick="invertirOrg()">Invertir orden</button>
                                        </div>
                                        <div id="infoOrg" class="infoOrg"></div>
                                        <div id="gridOrg" class="gridOrg"></div>

                                        <!-- Orden que se envía al servidor (visible solo si el visor no está disponible) -->
                                        <div id="ordenManual" style="display:none;">
                                            <span class="fijoLabel">Nuevo orden de páginas:</span>
                                            <input type="text" id="txtOrden" name="txtOrden" class="textBoxDatosIngreso" style="width:60%;" placeholder="Ejemplo: 3,1,2,5-8" autocomplete="off" />
                                            <div class="ayudaPdf">Use guion para rangos (5-8) y rangos invertidos (8-5). Las páginas que no escriba se eliminan.</div>
                                        </div>
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" style="text-align:center;">
                                        <button type="submit" name="accion" value="organizar" class="miBoton btnRegistrar" onclick="return validar('organizar');">Organizar páginas</button>
                                    </td>
                                </tr>
                            </table>
                        </div>

                        <!-- ===== 4. IMAGEN A PDF ===== -->
                        <div id="tab-imagenes" class="panelPdf">
                            <table width="100%">
                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">Imágenes: *</span></td>
                                    <td>
                                        <input type="file" id="fileImg" name="fileImg" multiple="multiple" accept=".jpg,.jpeg,.png,.bmp,.gif,.tif,.tiff,image/*" class="textBoxDatosIngreso" style="width:98%;"
                                               onchange="alAgregar('fileImg','lstImg',['jpg','jpeg','png','bmp','gif','tif','tiff'])" />
                                    </td>
                                </tr>
                                <tr>
                                    <td class="primeraColumna"><span class="fijoLabel">Tamaño de página:</span></td>
                                    <td>
                                        <select id="tamPagina" name="tamPagina" class="textBoxDatosIngreso">
                                            <option value="a4">A4 (la imagen se ajusta a la hoja)</option>
                                            <option value="original">Tamaño original de la imagen</option>
                                        </select>
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" class="ayudaPdf">
                                        Cada imagen será una página, en el orden de la lista (use ↑ ↓ para cambiarlo). Formatos: JPG, PNG, BMP, GIF y TIFF.
                                        Los JPG se incrustan tal cual, sin recomprimir.
                                        <ol id="lstImg" class="listaOrden"></ol>
                                    </td>
                                </tr>
                                <tr>
                                    <td colspan="2" style="text-align:center;">
                                        <button type="button" class="miBoton btnRegistrar" onclick="limpiarLista('fileImg','lstImg')">Limpiar lista</button>
                                        <button type="submit" name="accion" value="imagenes" class="miBoton btnRegistrar" onclick="return validar('imagenes');">Convertir a PDF</button>
                                    </td>
                                </tr>
                            </table>
                        </div>
                    </td>
                </tr>
                <tr>
                    <td>
                        <div style="text-align: center;">
                            <asp:Button ID="btnDescargarExcel" runat="server" Text="Descargar resultado"
                                CssClass="miBoton btnRegistrar" Visible="false" />
                        </div>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
            </table>
        </div>

        <asp:Panel ID="pnlLoading" runat="server" CssClass="loadingPanel" Style="display:none;">
            <div class="loadingOverlay">
                <div class="spinner"></div>
                <p>Procesando, por favor espere...</p>
            </div>
        </asp:Panel>

    </asp:Panel>

</asp:Content>