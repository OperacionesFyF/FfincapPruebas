Imports System.Data.OleDb
Imports System.Globalization
Imports System.IO
Imports System.Xml

Public Class SubirBdRadicaciones
    Inherits System.Web.UI.Page


#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim azureFile As New AzureFile
    Dim gestionarError As New GestionarError

#End Region

#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Acciones objetos"

    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            CargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub btnResultado_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnResultado.Click
        Try
        Catch ex As Exception
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub CargarArchivo()

        If Me.FileUploader.HasFile Then
            If Me.txtFecInicio.Text <> "" And Me.txtFecFinal.Text <> "" Then
                Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
                Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
                Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
                FileUploader.SaveAs(csvFilePath)
                Dim timeStamp As String = DateTime.Now.ToString("yyyyMMddHHmmss")
                Dim newCsvFileName As String = $"ArchivoGenerado_{timeStamp}.csv"
                Dim newCsvFilePath As String = Path.Combine(uploadFolderPath, newCsvFileName)
                Dim encabezado As Boolean = False
                Dim leeCsvEncabezado As Boolean = False
                Dim formatoFecha As String = "yyyy-MM-dd"
                Dim fecInicio As DateTime
                Dim fecFinal As DateTime
                If DateTime.TryParseExact(Me.txtFecInicio.Text, formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fecInicio) Then
                Else
                    reportarError("No se logro convertir la fecha inicio: " & Me.txtFecInicio.Text)
                End If
                If DateTime.TryParseExact(Me.txtFecFinal.Text, formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fecFinal) Then
                Else
                    reportarError("No se logro convertir la fecha final: " & Me.txtFecFinal.Text)
                End If
                Using reader As New StreamReader(csvFilePath)
                    Using writer As New StreamWriter(newCsvFilePath, False, Encoding.UTF8)
                        If encabezado = False Then
                            writer.WriteLine("NIT;NUMERO IDENTIFICACION;APELLIDOS NOMBRES;No. RADICACION;FECHA INICIO;FECHA FIN;DIAS;TIPO CONTINGENCIA;DIAGNOSTICO;ESTADO INCAPACIDAD;CODEPS;FECHA RECEPCION;No. INCAPACIDAD/RADICADO;FECHA CAUSACION;VALOR INCAPACIDAD;NUMDIAREC;FECHA DE PAGO;VALAPR;No. COMPROBANTE PAGO/RC;CAUSAL DEVOLUCION;OBSERVACIONES DEVOLUCION/NEGACION")
                            encabezado = True
                        End If
                        Do While Not reader.EndOfStream
                            Dim line As String = reader.ReadLine()
                            If leeCsvEncabezado = False Then
                                leeCsvEncabezado = True
                            Else
                                Dim dataParts As String() = line.Split(";"c)
                                Dim fecSistemDato As DateTime
                                If DateTime.TryParseExact(dataParts(67), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fecSistemDato) Then
                                Else
                                    reportarError("No se logro convertir la fecha inicio: " & dataParts(67))
                                End If
                                If fecSistemDato >= fecInicio And fecSistemDato <= fecFinal Then
                                    Debug.WriteLine("fecSistemDato = " & fecSistemDato)
                                    Dim nit As String = verificarNit(dataParts(2))
                                    Dim numeroIdenti As String = dataParts(3)
                                    Dim nombres As String = verificarCaracteresLetras(dataParts(33))
                                    Dim numRadicacion As String = dataParts(1)
                                    Dim fechaInicio As String = cambiarFormatoFecha(dataParts(5))
                                    Dim fechaFin As String = cambiarFormatoFecha(dataParts(6))
                                    Dim diasIncap As String = dataParts(7)
                                    Dim contingencia As String = dataParts(10)
                                    Dim diagnostico As String = dataParts(8)
                                    Dim estadoIncap As String = dataParts(14)
                                    Dim codEps As String = dataParts(46)
                                    Dim fechaRecep As String = cambiarFormatoFecha(dataParts(4))
                                    Dim numRad As String = verificarCero(dataParts(22))
                                    Dim fechaCausa As String = cambiarFormatoFecha(dataParts(26))
                                    Dim valorIncap As String = verificarUno(dataParts(27))
                                    Dim numdiarec As String = verificarNullVacio(dataParts(57))
                                    Dim fechaPago As String = cambiarFormatoFechaPago(dataParts(66))
                                    Dim valorPagado As String = dataParts(58)
                                    Dim comprobantePago As String = verificarCeroVacio(verificarCaracteres(dataParts(65)))
                                    Dim causalDev As String = verificarCeroVacio(dataParts(61))
                                    Dim observaciones As String = verificarCeroVacio(dataParts(62))
                                    writer.WriteLine($"{nit};{numeroIdenti};{nombres};{numRadicacion};{fechaInicio};{fechaFin};{diasIncap};{contingencia};{diagnostico};{estadoIncap};{codEps};{fechaRecep};{numRad};{fechaCausa};{valorIncap};{numdiarec};{fechaPago};{valorPagado};{comprobantePago};{causalDev};{observaciones}")
                                End If
                            End If
                        Loop
                    End Using
                End Using
                Response.Clear()
                Response.ContentType = "application/octet-stream"
                Response.AppendHeader("Content-Disposition", "attachment; filename=" + newCsvFileName)
                Response.TransmitFile(newCsvFilePath)
                Response.End()
            Else
            End If
        Else
            Response.Write("No se ha seleccionado ningún archivo para cargar.")
        End If
    End Sub
    Private Sub generarArchivo(originalCsvFilePath As String, newCsvFilePath As String)
        Try
            Dim encabezado As Boolean = False
            Dim leeCsvEncabezado As Boolean = False
            Dim formatoFecha As String = "yyyy-MM-dd"
            Dim fecInicio As DateTime
            Dim fecFinal As DateTime
            If DateTime.TryParseExact(Me.txtFecInicio.Text, formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fecInicio) Then
            Else
                reportarError("No se logro convertir la fecha inicio: " & Me.txtFecInicio.Text)
            End If
            If DateTime.TryParseExact(Me.txtFecFinal.Text, formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fecFinal) Then
            Else
                reportarError("No se logro convertir la fecha final: " & Me.txtFecFinal.Text)
            End If
            Using reader As New StreamReader(originalCsvFilePath)
                Using writer As New StreamWriter(newCsvFilePath, False, Encoding.UTF8)
                    If encabezado = False Then
                        writer.WriteLine("NIT;NUMERO IDENTIFICACION;APELLIDOS NOMBRES;No. RADICACION;FECHA INICIO;FECHA FIN;DIAS;TIPO CONTINGENCIA;DIAGNOSTICO;ESTADO INCAPACIDAD;CODEPS;FECHA RECEPCION;No. INCAPACIDAD/RADICADO;FECHA CAUSACION;VALOR INCAPACIDAD;NUMDIAREC;FECHA DE PAGO;VALAPR;No. COMPROBANTE PAGO/RC;CAUSAL DEVOLUCION;OBSERVACIONES DEVOLUCION/NEGACION")
                        encabezado = True
                    End If
                    Do While Not reader.EndOfStream
                        Dim line As String = reader.ReadLine()
                        If leeCsvEncabezado = False Then
                            leeCsvEncabezado = True
                        Else
                            Dim dataParts As String() = line.Split(";"c)
                            Dim fecSistemDato As DateTime
                            If DateTime.TryParseExact(dataParts(67), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fecSistemDato) Then
                            Else
                                reportarError("No se logro convertir la fecha inicio: " & dataParts(67))
                            End If
                            If fecSistemDato >= fecInicio And fecSistemDato <= fecFinal Then
                                Debug.WriteLine("fecSistemDato = " & fecSistemDato)
                                Dim nit As String = verificarNit(dataParts(2))
                                Dim numeroIdenti As String = dataParts(3)
                                Dim nombres As String = verificarCaracteresLetras(dataParts(33))
                                Dim numRadicacion As String = dataParts(1)
                                Dim fechaInicio As String = cambiarFormatoFecha(dataParts(5))
                                Dim fechaFin As String = cambiarFormatoFecha(dataParts(6))
                                Dim diasIncap As String = dataParts(7)
                                Dim contingencia As String = dataParts(10)
                                Dim diagnostico As String = dataParts(8)
                                Dim estadoIncap As String = dataParts(14)
                                Dim codEps As String = dataParts(46)
                                Dim fechaRecep As String = cambiarFormatoFecha(dataParts(4))
                                Dim numRad As String = verificarCero(dataParts(22))
                                Dim fechaCausa As String = cambiarFormatoFecha(dataParts(26))
                                Dim valorIncap As String = verificarUno(dataParts(27))
                                Dim numdiarec As String = verificarNullVacio(dataParts(57))
                                Dim fechaPago As String = cambiarFormatoFechaPago(dataParts(66))
                                Dim valorPagado As String = dataParts(58)
                                Dim comprobantePago As String = verificarCeroVacio(verificarCaracteres(dataParts(65)))
                                Dim causalDev As String = verificarCeroVacio(dataParts(61))
                                Dim observaciones As String = verificarCeroVacio(dataParts(62))
                                writer.WriteLine($"{nit};{numeroIdenti};{nombres};{numRadicacion};{fechaInicio};{fechaFin};{diasIncap};{contingencia};{diagnostico};{estadoIncap};{codEps};{fechaRecep};{numRad};{fechaCausa};{valorIncap};{numdiarec};{fechaPago};{valorPagado};{comprobantePago};{causalDev};{observaciones}")
                            End If
                        End If
                    Loop
                End Using
            End Using
        Catch ex As Exception
            Response.Write("Error al guardar los datos por fila en el nuevo CSV: " & ex.Message)
        End Try
    End Sub
    Public Function cambiarFormatoFecha(fechaIngresada As String) As String
        Try
            If fechaIngresada.Equals("0000-00-00") OrElse fechaIngresada.Equals("0") Then
                Return ""
            Else
                Dim fechaFormateada As String
                If fechaIngresada.ToString().Trim() = "" Then
                    fechaFormateada = "0000-00-00"
                Else
                    fechaFormateada = CDate(fechaIngresada.ToString()).ToString("yyyy-MM-dd")
                End If
                Return fechaFormateada
            End If
        Catch ex As Exception
            Return ""
        End Try
    End Function
    Public Function cambiarFormatoFechaPago(fechaIngresada As String) As String
        Try
            If fechaIngresada.Equals("0000-00-00") OrElse fechaIngresada.Equals("0") Then
                Return ""
            Else
                Dim fechaFormateada As String
                If fechaIngresada.ToString().Trim() = "" Then
                    fechaFormateada = ""
                Else
                    fechaFormateada = CDate(fechaIngresada.ToString()).ToString("yyyy-MM-dd")
                End If
                Return fechaFormateada
            End If
        Catch ex As Exception
            Return ""
        End Try
    End Function
    Public Function verificarNit(nit As String) As String
        Try
            If nit.ToString().Trim() = "8600023043" Then
                Return "860002304"
            Else
                Return nit
            End If
        Catch ex As Exception
            Return "error en la conversion del nit: " & nit
        End Try
    End Function
    Public Function verificarCeroVacio(valor As String) As String
        If valor.ToString().Trim() = "0" Or String.IsNullOrWhiteSpace(valor) Or valor.ToString().Equals("NULL", StringComparison.OrdinalIgnoreCase) Then
            Return ""
        Else
            Return valor
        End If
    End Function
    Public Function verificarCaracteres(texto As String) As String
        Try
            texto = texto.Trim()
            texto = texto.Replace("""", "")
            Return texto
        Catch ex As Exception
            Debug.WriteLine("Arrojó el siguiente error: " & ex.Message)
            Return ""
        End Try
    End Function
    Public Function verificarCaracteresLetras(texto As String) As String
        Try
            Dim textoNormalizado As String = New String(texto.Normalize(NormalizationForm.FormD).Where(Function(ch) CharUnicodeInfo.GetUnicodeCategory(ch) <> UnicodeCategory.NonSpacingMark).ToArray())
            texto = textoNormalizado.Replace("Ãƒâ€˜˜", "Ñ").
            Replace("ÃƒÂ", "A").
            Replace("Ãƒâ€°", "E").
            Replace("Ãƒâ€œ", "O").
            Replace("ÃƒÂ", "I").
            Replace("Ã‘", "Ñ").
            Replace("Aa", "Ñ").
            Replace("A‘", "Ñ").
            Replace("AAA", "Ñ").
            Replace("""", "")
            Return texto
        Catch ex As Exception
            Console.WriteLine("Arrojó el siguiente error: " & ex.Message)
            Return ""
        End Try
    End Function
    Public Function verificarNullVacio(dato As String) As String
        Try
            If dato.Equals("NULL", StringComparison.OrdinalIgnoreCase) Or String.IsNullOrWhiteSpace(dato) Or dato.Equals("0") Then
                Return "0"
            Else
                Return dato
            End If
        Catch ex As Exception
            Return "Error"
        End Try
    End Function
    Public Function verificarCero(valor As String) As String
        Try
            If valor = "0" Then
                Return ""
            Else
                Return valor
            End If
        Catch ex As Exception
            Return "Error"
        End Try
    End Function
    Public Function verificarUno(valor As String) As String
        Try
            If valor = "1" Then
                Return "0"
            Else
                Return valor
            End If
        Catch ex As Exception
            Return "Error"
        End Try
    End Function

#End Region

#Region "Procesamiento OK"

    Private Sub ocultarProcesamientoOk()
        Try
            Dim maestra As Control
            Dim pagina As Control
            Dim content As Control
            Dim ocultar As Boolean
            For Each maestra In Page.Controls
                For Each pagina In maestra.Controls
                    For Each content In pagina.Controls
                        If content.ID = "ContentPlaceHolder2" Then
                            For Each tabla In content.Controls
                                For Each filastabla In tabla.Controls
                                    For Each celdasFilas In filastabla.Controls
                                        For Each objetos In celdasFilas.Controls
                                            ocultar = False
                                            If Not objetos.ID Is Nothing Then
                                                If objetos.ID.ToString.Substring(0, 3) = "lbl" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "txt" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "img" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "tbl" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "btn" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "ddl" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 2) = "gv" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "mvi" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 4) = "File" Then
                                                    ocultar = True
                                                End If
                                                If ocultar Then
                                                    objetos.Visible = False
                                                End If
                                            End If
                                        Next
                                    Next
                                Next
                            Next
                        End If
                    Next
                Next
            Next
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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

#Region "Control Log"

    'Sub RegistrarLog(ByRef pi_sAccion As String, ByRef pi_sDetalle As String, ByRef pi_sUsuario As String, ByRef pi_sFecha As String)
    '    Try
    '        sqlLog = "INSERT INTO CONTROLPRESUPUESTAL..LOGCAMBIOS " &
    '                " VALUES ('" & pi_sAccion & "','" & pi_sDetalle.Replace("'", "*") & "---" & pi_sUsuario & "---" & pi_sFecha & "')"
    '        cls.Ejecutar(sqlLog)
    '    Catch ex As Exception
    '        Throw New Exception(ex.Message)
    '    End Try
    'End Sub

#End Region

End Class