Imports System.Data.SqlClient
Imports System.Threading.Tasks
Imports Azure.Storage.Files.Shares
Imports Azure.Identity
Imports Microsoft.Graph
Public Class ListadoSeguimientoCumplimiento
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Request.QueryString("vistaPDF") = "true" Then
            MostrarPdfDesdeAzure()
            Return
        End If
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                sql = $"SELECT idperfil FROM usuarios WHERE email = '{Session("Email")}'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    Session("perfilUsuario") = Convert.ToInt32(ds.Tables(0).Rows(0)("idperfil"))
                Else
                    Session("perfilUsuario") = 0
                End If
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function obtenerFilaEstado(sender As Object, ByRef fila As GridViewRow) As Boolean
        Dim boton As ImageButton = CType(sender, ImageButton)
        Dim celda As TableCell = boton.Parent
        fila = CType(celda.Parent, GridViewRow)
        Return True
    End Function
    Protected Sub imgbttPrimerC_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila) Then

                Session("numRadicado") = fila.Cells(1).Text
                Dim noRadicacion As String = Session("numRadicado").ToString()

                sql = $"SELECT FechaPrimerC, No_radicacion 
                FROM {database}..SeguimientoCumplimiento 
                WHERE No_radicacion = '{noRadicacion}'"

                ds = cls.CrearDS(sql)

                If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then

                    Dim fechaPrimerC As String = ""

                    If Not IsDBNull(ds.Tables(0).Rows(0)("FechaPrimerC")) Then
                        fechaPrimerC = Convert.ToDateTime(ds.Tables(0).Rows(0)("FechaPrimerC")).ToString("dd/MM/yyyy")
                    End If

                    mostrarModal(
                    "Primer Correo Enviado de Cumplimiento",
                    $"El primer correo se envió el día {fechaPrimerC}"
                )
                Else
                    mostrarModal(
                    "Información",
                    "No se encontró información del primer correo enviado."
                )
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function convertirConting(tipo As Integer) As String
        Select Case tipo
            Case 0, 1, 2, 3
                Return "GENERAL"
            Case 4
                Return "TRANSITO"
            Case 5
                Return "MATERNIDAD"
            Case 6
                Return "PATERNIDAD"
            Case 7, 8
                Return "ACCITRABAJO"
            Case 9
                Return "ENFERPROF"
            Case Else
                Return "GENERAL"
        End Select
    End Function
    Protected Async Sub imgbttSegundoC_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(boton.NamingContainer, GridViewRow)

            Dim noRadicacion As String = fila.Cells(2).Text.Trim()
            Dim nit As String = fila.Cells(3).Text.Trim()
            Dim numeroIdent As String = fila.Cells(4).Text.Trim()

            ' Obtener datos de seguimiento
            sql = $"SELECT Id, FechaPrimerC, FechaSegundoC FROM {database}..SeguimientoCumplimiento 
                WHERE No_radicacion = '{noRadicacion}' AND nit = '{nit}'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe registro de seguimiento para esta radicación.")
                Return
            End If

            Dim idSeguimiento As Integer = Convert.ToInt32(ds.Tables(0).Rows(0)("Id"))

            If Not IsDBNull(ds.Tables(0).Rows(0)("FechaSegundoC")) Then
                reportarAdvertencia("El segundo contacto ya fue enviado el " &
                Convert.ToDateTime(ds.Tables(0).Rows(0)("FechaSegundoC")).ToString("dd/MM/yyyy") & ".")
                Return
            End If

            ' Obtener documentos faltantes de la radicación
            sql = $"SELECT * FROM {database}..RADICACIONES_FORMULARIOS 
                WHERE NUM_RADICACION_WEB = '{noRadicacion}' AND NIT = '{nit}'"
            Dim dsRad As DataSet = cls.CrearDS(sql)

            If dsRad.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró información de la radicación.")
                Return
            End If

            Dim reg As DataRow = dsRad.Tables(0).Rows(0)
            Dim docIncMed As String = reg("DOC_INCAP_MEDICA").ToString().Trim()
            Dim docResAte As String = reg("DOC_RESUMEN_ATENCION").ToString().Trim()
            Dim docFotCed As String = reg("DOC_FOTO_CEDULA").ToString().Trim()
            Dim docRegCiv As String = reg("DOC_REG_CIV_NACIMIENTO").ToString().Trim()
            Dim docFurips As String = reg("DOC_FURIPS").ToString().Trim()
            Dim docIncMedMad As String = reg("DOC_INCAP_MEDICA_MADRE").ToString().Trim()
            Dim observDocs As String = If(IsDBNull(reg("OBSERVACIONES_DOCS")), "", reg("OBSERVACIONES_DOCS").ToString().Trim())
            Dim tipoConti As Integer = Convert.ToInt32(reg("TIPO_CONTINGENCIA"))
            Dim tipo As String = convertirConting(tipoConti)
            Dim fecRadicSis As String = If(IsDBNull(reg("FEC_RADICACION_SIST")), "", Convert.ToDateTime(reg("FEC_RADICACION_SIST")).ToString("yyyy-MM-dd"))

            Dim docsFaltan As New List(Of String)
            Select Case tipo
                Case "GENERAL", "ACCITRABAJO", "ENFERPROF"
                    If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                    If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                    If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                Case "MATERNIDAD"
                    If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                    If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                    If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                    If docRegCiv = "N" Then docsFaltan.Add("Registro civil de nacimiento")
                Case "PATERNIDAD"
                    If docRegCiv = "N" Then docsFaltan.Add("Registro civil de nacimiento")
                    If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                    If docIncMedMad = "N" Then docsFaltan.Add("Incapacidad médica de la madre")
                    If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                Case "TRANSITO"
                    If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                    If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                    If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                    If docFurips = "N" Then docsFaltan.Add("Furips (Accidente de tránsito)")
            End Select

            ' Obtener correo del colaborador
            Dim correoColaborador As String = ""
            sql = $"SELECT TOP 1 EMAIL FROM {database}..EMPLEADOS_FORM 
                WHERE NUMERO_IDENTIFICACION = '{numeroIdent}' AND NIT_EMPRESA = '{nit}'"
            Dim dsEmail As DataSet = cls.CrearDS(sql)
            If dsEmail.Tables(0).Rows.Count > 0 Then
                correoColaborador = dsEmail.Tables(0).Rows(0)("EMAIL").ToString().Trim()
            End If

            If String.IsNullOrEmpty(correoColaborador) Then
                reportarAdvertencia("No se encontró correo electrónico para el colaborador.")
                Return
            End If

            Dim notaObservDocs As String = If(String.IsNullOrWhiteSpace(observDocs), "", "Nota: " & observDocs)

            ' Enviar correo de segundo contacto
            Dim correoSvc As New Correo()

            Await correoSvc.enviarCorreoHusiOutlook(
            correoColaborador, "", "", "", "", "segundoContactoAnalista",
            noRadicacion, fecRadicSis, "", "", String.Join(", ", docsFaltan), notaObservDocs)
            ' Actualizar FechaSegundoC
            sql = $"UPDATE {database}..SeguimientoCumplimiento 
                SET FechaSegundoC = @Fecha WHERE Id = @Id"
            Using conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@Fecha", DateTime.Today)
                    cmd.Parameters.AddWithValue("@Id", idSeguimiento)
                    conn.Open()
                    cmd.ExecuteNonQuery()
                End Using
            End Using

            reportarExito("Segundo correo de cumplimiento enviado correctamente.")
            cargarBusqueda()

        Catch ex As Exception
            reportarError("Error al enviar segundo correo de cumplimiento: " & ex.Message)
        End Try
    End Sub

    Private Sub mostrarModal(titulo As String, contenido As String)
        myModal.Style("display") = "block"
        tituloModal.InnerText = titulo
        textoContenModal.InnerText = contenido
    End Sub
    Protected Async Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptarModal.Click
        Try
            Dim noRadicacion As String = hdfNumRadicado.Value

            Await BuscarYMostrarCorreoPDF(noRadicacion)

        Catch ex As Exception
            reportarError("Error al buscar el correo: " & ex.Message)
        End Try
    End Sub

    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        Try
            sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", "Husi"))
            Dim dsConfig As DataSet = cls.CrearDSParametros(sql, parametros)

            Dim tenantId As String = ""
            Dim clientId As String = ""
            Dim clientSecret As String = ""

            If dsConfig IsNot Nothing AndAlso dsConfig.Tables.Count > 0 AndAlso dsConfig.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = dsConfig.Tables(0).Rows(0)
                tenantId = row("tenantId").ToString()
                clientId = row("clientId").ToString()
                clientSecret = row("clientSecret").ToString()
            Else
                Throw New Exception("No se encontró configuración de correo.")
            End If

            Dim credential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(credential, {"https://graph.microsoft.com/.default"})
            Return graphClient

        Catch ex As Exception
            Throw New Exception("Error obteniendo GraphClient: " & ex.Message)
        End Try
    End Function

    Private Async Function BuscarYMostrarCorreoPDF(noRadicacion As String) As Task
        Try
            sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", "Husi"))
            Dim dsConfig As DataSet = cls.CrearDSParametros(sql, parametros)

            Dim correoRemitente As String = ""
            If dsConfig IsNot Nothing AndAlso dsConfig.Tables.Count > 0 AndAlso dsConfig.Tables(0).Rows.Count > 0 Then
                correoRemitente = dsConfig.Tables(0).Rows(0)("correo").ToString().Trim()
            End If

            If String.IsNullOrEmpty(correoRemitente) Then
                Throw New Exception("No se encontró el correo remitente en la configuración.")
            End If

            Dim graphClient = Await GetGraphClient()

            ' *** CORRECCIÓN: encadenar en una sola expresión sin saltos de línea con punto inicial ***
            Dim filtro As String = $"contains(subject,'Los siguientes soportes presentan inconsistencias') and contains(subject,'{noRadicacion}')"

            Dim mensajes = Await graphClient.Users(correoRemitente).MailFolders("SentItems").Messages.GetAsync(Sub(config)
                                                                                                                   config.QueryParameters.Filter = filtro
                                                                                                                   config.QueryParameters.Top = 1
                                                                                                                   config.QueryParameters.Select = New String() {"id", "subject", "body", "sentDateTime"}
                                                                                                               End Sub)

            If mensajes Is Nothing OrElse mensajes.Value Is Nothing OrElse mensajes.Value.Count = 0 Then
                filtro = $"contains(subject,'{noRadicacion}')"
                mensajes = Await graphClient.Users(correoRemitente).MailFolders("SentItems").Messages.GetAsync(Sub(config)
                                                                                                                   config.QueryParameters.Filter = filtro
                                                                                                                   config.QueryParameters.Top = 10
                                                                                                                   config.QueryParameters.Select = New String() {"id", "subject", "body", "sentDateTime"}
                                                                                                               End Sub)
            End If

            If mensajes Is Nothing OrElse mensajes.Value Is Nothing OrElse mensajes.Value.Count = 0 Then
                reportarAdvertencia("No se encontró ningún correo relacionado con la radicación " & noRadicacion & " en la carpeta de enviados.")
                Return
            End If

            Dim mensajeEncontrado As Microsoft.Graph.Models.Message = Nothing
            For Each msg In mensajes.Value
                Dim cuerpo As String = If(msg.Body IsNot Nothing, msg.Body.Content, "")
                If cuerpo.ToLower().Contains("no fue recepcionado exitosamente") Then
                    mensajeEncontrado = msg
                    Exit For
                End If
            Next

            If mensajeEncontrado Is Nothing Then
                mensajeEncontrado = mensajes.Value(0)
            End If

            Dim htmlCorreo As String = If(mensajeEncontrado.Body IsNot Nothing, mensajeEncontrado.Body.Content, "")
            Dim asunto As String = If(mensajeEncontrado.Subject, "Correo")
            Dim fechaEnvio As String = ""
            If mensajeEncontrado.SentDateTime.HasValue Then
                fechaEnvio = mensajeEncontrado.SentDateTime.Value.ToString("dd/MM/yyyy HH:mm")
            End If

            Dim htmlCompleto As String = "<html><head><meta charset='utf-8'/></head><body>" &
                                     "<h3>Asunto: " & asunto & "</h3>" &
                                     "<p><strong>Fecha de envío:</strong> " & fechaEnvio & "</p>" &
                                     "<hr/>" & htmlCorreo & "</body></html>"

            GenerarYMostrarPDF(htmlCompleto, noRadicacion)

        Catch ex As Exception
            Throw New Exception("Error al buscar el correo en enviados: " & ex.Message)
        End Try
    End Function

    Private Sub GenerarYMostrarPDF(htmlContenido As String, noRadicacion As String)
        Try
            Using ms As New System.IO.MemoryStream()
                Dim writer As New iText.Kernel.Pdf.PdfWriter(ms)
                Dim pdfDoc As New iText.Kernel.Pdf.PdfDocument(writer)
                Dim document As New iText.Layout.Document(pdfDoc, iText.Kernel.Geom.PageSize.A4)

                ' Fuente estándar
                Dim font As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA)
                Dim fontBold As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA_BOLD)

                ' Extraer asunto y fecha del HTML para mostrarlos
                Dim textoLimpio As String = System.Text.RegularExpressions.Regex.Replace(htmlContenido, "<[^>]*>", " ")
                textoLimpio = System.Net.WebUtility.HtmlDecode(textoLimpio)
                textoLimpio = System.Text.RegularExpressions.Regex.Replace(textoLimpio, "\s{2,}", " ").Trim()

                ' Título
                Dim titulo As New iText.Layout.Element.Paragraph("Correo de Cumplimiento - Radicación: " & noRadicacion)
                titulo.SetFont(fontBold).SetFontSize(14)
                document.Add(titulo)

                document.Add(New iText.Layout.Element.LineSeparator(New iText.Kernel.Pdf.Canvas.Draw.SolidLine()))

                ' Contenido
                Dim contenido As New iText.Layout.Element.Paragraph(textoLimpio)
                contenido.SetFont(font).SetFontSize(10)
                document.Add(contenido)

                document.Close()

                Dim pdfBytes As Byte() = ms.ToArray()

                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"inline; filename=Correo_{noRadicacion}.pdf")
                Response.AddHeader("Content-Length", pdfBytes.Length.ToString())
                Response.BinaryWrite(pdfBytes)
                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()
            End Using

        Catch ex As Exception
            Throw New Exception("Error al generar el PDF: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        myModal.Style("display") = "none"
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT NIT " &
    " FROM " & database & "..EMPRESAS " &
    " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()

            sql = "SELECT TOP 100 R.* " &
          " FROM " & database & "..RADICACIONES R " &
          " INNER JOIN " & database & "..SeguimientoCumplimiento SC " &
          "   ON CAST(SC.No_radicacion AS VARCHAR(20)) = R.NO_RADICACION " &
          "   AND CAST(SC.nit AS VARCHAR(20)) = R.NIT " &
          " WHERE R.NIT = '" & nit & "' " &
          " ORDER BY R.FECHA_RECEPCION DESC"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen incapacidades con seguimiento registrado.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarBusqueda()
        Try
            sql = "SELECT NIT " &
    " FROM " & database & "..EMPRESAS " &
    " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()

            Dim queryBase As String =
" FROM " & database & "..RADICACIONES R " &
" INNER JOIN " & database & "..SeguimientoCumplimiento SC " &
"   ON CAST(SC.No_radicacion AS VARCHAR(20)) = R.NO_RADICACION " &
"   AND CAST(SC.nit AS VARCHAR(20)) = R.NIT " &
" WHERE R.NIT = '" & nit & "' "

            Dim filtros As String = ""

            If Me.txtBusNumRad.Text.Trim() <> "" Then
                filtros &= " AND R.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If

            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                filtros &= " AND R.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If

            If Me.txtBusFecIni.Text.Trim() <> "" Then
                filtros &= " AND R.FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If

            If Me.txtBusFecFF.Text.Trim() <> "" Then
                filtros &= " AND R.FECHA_RECEPCION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If

            sql = "SELECT TOP 100 R.* " & queryBase & filtros & " ORDER BY R.FECHA_RECEPCION DESC"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_DataBound(sender As Object, e As EventArgs) Handles grdConfi.DataBound
        Try
            Dim perfil As Integer = 0
            If Session("perfilUsuario") IsNot Nothing Then
                perfil = Convert.ToInt32(Session("perfilUsuario"))
            End If

            ' Obtener todos los registros de SeguimientoCumplimiento de una sola vez
            sql = $"SELECT No_radicacion, FechaPrimerC, FechaSegundoC FROM {database}..SeguimientoCumplimiento"
            Dim dsSeg As DataSet = cls.CrearDS(sql)
            Dim seguimientos As New Dictionary(Of String, DataRow)()
            For Each row As DataRow In dsSeg.Tables(0).Rows
                Dim key As String = row("No_radicacion").ToString().Trim()
                If Not seguimientos.ContainsKey(key) Then
                    seguimientos(key) = row
                End If
            Next

            For Each fila As GridViewRow In grdConfi.Rows
                Dim btnPdf As ImageButton = CType(fila.FindControl("UnirYDescargarPdfs"), ImageButton)
                If btnPdf IsNot Nothing Then btnPdf.Visible = True

                Dim btnSegundo As ImageButton = CType(fila.FindControl("imgbttSegundoC"), ImageButton)
                If btnSegundo IsNot Nothing Then
                    btnSegundo.Visible = False  ' oculto por defecto

                    Dim noRad As String = fila.Cells(2).Text.Trim()
                    If seguimientos.ContainsKey(noRad) Then
                        Dim segRow As DataRow = seguimientos(noRad)
                        Dim yaEnvioSegundo As Boolean = Not IsDBNull(segRow("FechaSegundoC"))

                        If Not yaEnvioSegundo AndAlso Not IsDBNull(segRow("FechaPrimerC")) Then
                            Dim fechaPrimer As Date = Convert.ToDateTime(segRow("FechaPrimerC"))
                            Dim diasHabiles As Integer = ContarDiasHabiles(fechaPrimer, DateTime.Today)
                            If diasHabiles >= 3 Then
                                btnSegundo.Visible = True
                            End If
                        End If
                    End If
                End If

                If perfil = 4 Then
                    For Each col As DataControlField In grdConfi.Columns
                        If col.HeaderText = "Rechazada" OrElse
                       col.HeaderText = "Autoriza pago" OrElse
                       col.HeaderText = "Autoriza sin pago" Then
                            col.Visible = True
                        End If
                    Next
                End If
            Next

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Function ContarDiasHabiles(fechaInicio As Date, fechaFin As Date) As Integer
        Dim dias As Integer = 0
        Dim fecha As Date = fechaInicio.Date
        Do While fecha < fechaFin.Date
            fecha = fecha.AddDays(1)
            If fecha.DayOfWeek <> DayOfWeek.Saturday AndAlso
           fecha.DayOfWeek <> DayOfWeek.Sunday Then
                dias += 1
            End If
        Loop
        Return dias
    End Function
    Private Sub MostrarPdfDesdeAzure()
        Try
            Dim nit As String = Request.QueryString("nit")
            Dim numeroIdent As String = Request.QueryString("numeroIdent")
            Dim numeroRadicacion As String = Request.QueryString("radicacion")

            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroIdent) OrElse String.IsNullOrEmpty(numeroRadicacion) Then
                Throw New Exception("Parámetros inválidos.")
            End If

            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"

            Dim shareClient As New ShareClient(connectionString, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")

            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()

                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"inline; filename={numeroRadicacion}.pdf")

                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using

                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()
            Else
                Response.Write("<script>alert('El archivo PDF no se encontró.'); window.close();</script>")
            End If

        Catch ex As Exception
            Response.Write("<script>alert('Error al mostrar el PDF: " & ex.Message.Replace("'", "\'") & "'); window.close();</script>")
        End Try
    End Sub

    Protected Sub UnirYDescargarPdfs_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(boton.NamingContainer, GridViewRow)

            If fila.RowIndex < 0 OrElse grdConfi.DataKeys Is Nothing OrElse grdConfi.DataKeys.Count <= fila.RowIndex Then
                Throw New Exception("No se pudo obtener la fila seleccionada o los DataKeys.")
            End If

            Dim nit As String = fila.Cells(3).Text.Trim()
            Dim numeroRadicacion As String = fila.Cells(2).Text.Trim()
            Dim numeroIdent As String = fila.Cells(4).Text.Trim()

            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroRadicacion) OrElse String.IsNullOrEmpty(numeroIdent) Then
                Throw New Exception("Los valores NIT, NUM_RADICACION o NUMERO_IDENTIFICACION están vacíos o nulos.")
            End If

            Dim url As String = $"{Request.Url.AbsolutePath}?vistaPDF=true&nit={nit}&numeroIdent={numeroIdent}&radicacion={numeroRadicacion}"
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirPDF", $"window.open('{url}', '_blank');", True)

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", $"alert('Error al abrir el PDF: {ex.Message.Replace("'", "\'")}');", True)
        End Try
    End Sub

#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        ctrl.Visible = False
                        Exit For
                    End If
                Next
            End If
            If ctrl.HasControls() Then
                OcultarControles(ctrl.Controls, prefijos)
            End If
        Next
    End Sub
#End Region
#Region "Control Error - Advertencia"
    Private Sub reportarError(ByVal pi_sError As String)
        Try
            Me.lblError.Text = pi_sError
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub
    Private Sub inicializarError()
        Try
            Me.lblError.Visible = False
            Me.imgError.Visible = False
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub
    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertencia.Text = pi_sMensaje
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub
    Private Sub inicializarAdvertencia()
        Try
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub
    Private Sub reportarExito(ByVal pi_sMensaje As String)
        Try
            Me.lblExito.Text = pi_sMensaje
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
    Private Sub inicializarExito()
        Try
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
#End Region
End Class