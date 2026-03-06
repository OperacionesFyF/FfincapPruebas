Imports System.Web.UI

Public MustInherit Class BasePage
    Inherits System.Web.UI.Page

#Region "Controles abstractos - cada página los implementa"
    Protected MustOverride ReadOnly Property lblError() As Label
    Protected MustOverride ReadOnly Property imgError() As Image
    Protected MustOverride ReadOnly Property lblAdvertencia() As Label
    Protected MustOverride ReadOnly Property imgAdvertencia() As Image
    Protected MustOverride ReadOnly Property lblExito() As Label
    Protected MustOverride ReadOnly Property imgExito() As Image
#End Region

#Region "Control Error - Advertencia"
    Protected Sub MostrarMensaje(lbl As Label, img As Image, mensaje As String)
        lbl.Text = mensaje
        lbl.Visible = True
        img.Visible = True
    End Sub

    Protected Sub OcultarMensaje(lbl As Label, img As Image)
        lbl.Visible = False
        img.Visible = False
    End Sub

    Protected Sub reportarError(ByVal pi_sError As String)
        MostrarMensaje(lblError, imgError, pi_sError)
    End Sub

    Protected Sub inicializarError()
        OcultarMensaje(lblError, imgError)
    End Sub

    Protected Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        MostrarMensaje(lblAdvertencia, imgAdvertencia, pi_sMensaje)
    End Sub

    Protected Sub inicializarAdvertencia()
        OcultarMensaje(lblAdvertencia, imgAdvertencia)
    End Sub

    Protected Sub reportarExito(ByVal pi_sMensaje As String)
        MostrarMensaje(lblExito, imgExito, pi_sMensaje)
    End Sub

    Protected Sub inicializarExito()
        OcultarMensaje(lblExito, imgExito)
    End Sub
#End Region

#Region "Procesamiento OK"
    Protected Sub ocultarProcesamientoOk()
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

    Protected Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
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

End Class