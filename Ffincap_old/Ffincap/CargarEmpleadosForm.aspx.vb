Imports System.Globalization
Imports System.IO
Public Class CargarEmpleadosForm
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("databaseAzure").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargardetalle()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            cargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            sql = "SELECT EMPRESA " &
                    " FROM " & database & "..EMPRESAS WHERE NIT IN ('860015536') "
            ds = cls.CrearDSFormWeb(sql)
            Me.ddlEmpresa.DataSource = ds
            Me.ddlEmpresa.DataTextField = "EMPRESA"
            Me.ddlEmpresa.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarArchivo()
        Try
            Dim nombre As String = Session("nombre")
            If Me.FileUploader.HasFile Then
                Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
                Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
                Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
                FileUploader.SaveAs(csvFilePath)
                Using reader As New StreamReader(csvFilePath)
                    Dim leeCsvEncabezado As Boolean = False
                    Dim empleadosTotalLeidos As Integer = 0
                    Dim empleadosCargados As Integer = 0
                    Dim empleadosNoCargadosExiste As Integer = 0
                    Dim ccEmpleadosNoCargadosExiste As String = ""
                    Do While Not reader.EndOfStream
                        Dim line As String = reader.ReadLine()
                        If leeCsvEncabezado = False Then
                            leeCsvEncabezado = True
                        Else
                            Dim dataParts As String() = line.Split(";"c)
                            sql = " SELECT NIT FROM " & database & "..EMPRESAS " &
                                    " WHERE EMPRESA = '" & Me.ddlEmpresa.SelectedValue & "'"
                            ds = cls.CrearDSFormWeb(sql)
                            Dim nitEmpresa As String = ds.Tables(0).Rows(0)("NIT").ToString()
                            Dim nombresApellidos As String = dataParts(2).ToString().Trim() & " " & dataParts(1).ToString().Trim()
                            sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADOS_FORM " &
                                " WHERE NIT_EMPRESA = '" & nitEmpresa & "' AND " & "NUMERO_IDENTIFICACION = '" &
                                dataParts(0).ToString().Trim() & "'"
                            ds = cls.CrearDSFormWeb(sql)
                            Dim existeEmpleado As Integer = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                            empleadosTotalLeidos = empleadosTotalLeidos + 1
                            If existeEmpleado <= 0 Then
                                sql = " INSERT INTO EMPLEADOS_FORM (NIT_EMPRESA,NUMERO_IDENTIFICACION,APELLIDOS_NOMBRES,TELEFONO,EMAIL,EMAIL_JEFE,ACTIVO,IDENTIFICACION_JEFE)" &
                                    " VALUES ('" & nitEmpresa & "','" & dataParts(0).ToString().Trim() & "','" &
                                    nombresApellidos & "','','" & dataParts(3).ToString().Trim() & "','" &
                                    dataParts(7).ToString().Trim() & "','1','" & dataParts(4).ToString().Trim() & "')"
                                cls.EjecutarFormWeb(sql)
                                Dim logMessage As String = "Se insertó un nuevo empleado con los siguientes datos: " &
                                       "Identificación: " & dataParts(0).ToString().Trim() &
                                       ", NIT: " & nitEmpresa &
                                       ", Nombre: " & nombresApellidos &
                                       ", Email: " & dataParts(3).ToString().Trim() &
                                       ", Email del Jefe: " & dataParts(7).ToString().Trim() &
                                       ", Identificación del Jefe: " & dataParts(4).ToString().Trim() &
                                       ", Estado Activo: 1."
                                Dim logSqls As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                     "VALUES ('" & logMessage.Replace("'", "''") & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & nombre & "', 'CargarEmpleadosForm', '" & dataParts(0).ToString().Trim() & "')"
                                cls.Ejecutar(logSqls)
                                empleadosCargados = empleadosCargados + 1
                            ElseIf existeEmpleado >= 1 Then
                                sql = " UPDATE EMPLEADOS_FORM SET " &
                                    " APELLIDOS_NOMBRES = '" & nombresApellidos & "', EMAIL = '" & dataParts(3).ToString().Trim() & "', " &
                                    " EMAIL_JEFE = '" & dataParts(7).ToString().Trim() & "', IDENTIFICACION_JEFE = '" & dataParts(4).ToString().Trim() & "' " &
                                    " WHERE NUMERO_IDENTIFICACION = '" & dataParts(0).ToString().Trim() & "'"
                                cls.EjecutarFormWeb(sql)
                                Dim logMessages As String = "Se actualizó la información del empleado con identificación: " & dataParts(0).ToString().Trim() &
                                        ", los apellidos: " & nombresApellidos &
                                        ", Email: " & dataParts(3).ToString().Trim() &
                                        ", el email del jefe: " & dataParts(7).ToString().Trim() &
                                        ", la identificación del jefe: " & dataParts(4).ToString().Trim()
                                Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                    "VALUES ('" & logMessages.Replace("'", "''") & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & nombre & "', 'CargarEmpleadosForm', '" & dataParts(0).ToString().Trim() & "')"
                                cls.Ejecutar(logSql)
                                empleadosCargados = empleadosCargados + 1
                            Else
                                empleadosNoCargadosExiste = empleadosNoCargadosExiste + 1
                                ccEmpleadosNoCargadosExiste = ccEmpleadosNoCargadosExiste & " | " & dataParts(0).ToString().Trim()
                            End If
                        End If
                    Loop
                    ocultarProcesamientoOk()
                    reportarExito("Archivo: " & csvFileName & " fue cargado exitosamente.")
                    Me.txtTotalLeidas.Text = empleadosTotalLeidos
                    Me.txtNumCargaExitosa.Text = empleadosCargados
                    Me.txtNumCargaError.Text = empleadosNoCargadosExiste
                    Me.txtNumRadCargaError.Text = ccEmpleadosNoCargadosExiste
                    Me.lblTotalLeidas.Visible = True
                    Me.txtTotalLeidas.Visible = True
                    Me.lblNumCargaExitosa.Visible = True
                    Me.txtNumCargaExitosa.Visible = True
                    Me.lblNumCargaError.Visible = True
                    Me.txtNumCargaError.Visible = True
                    Me.lblNumRadCargaError.Visible = True
                    Me.txtNumRadCargaError.Visible = True
                End Using
            End If
        Catch ex As Exception
            reportarError(ex.Message)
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