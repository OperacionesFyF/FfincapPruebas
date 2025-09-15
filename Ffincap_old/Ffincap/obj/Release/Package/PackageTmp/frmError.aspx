<%@ Page Language="vb" MasterPageFile="~/Maestra.master" AutoEventWireup="false" CodeBehind="frmError.aspx.vb" Inherits="Ffincap.frmError" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" Runat="Server">
<style type="text/css">
    .TextLeft
    {
        TEXT-ALIGN: left;
    }
    .TextRight
    {
        TEXT-ALIGN: right;
    }
    .style3
    {
        width: 81px;
    }
    .style4
    {
        width: 116px;
    }
    .style5
    {
        height: 27px;
    }
    .style6
    {
        width: 81px;
        height: 27px;
    }
    .style7
    {
        width: 116px;
        height: 27px;
    }
    .style8
    {
        height: 23px;
    }
    .style10
    {
        width: 580px;
        height: 27px;
    }
    .style13
    {
        width: 138px;
        height: 27px;
    }
    .style14
    {
        width: 138px;
    }
    .style15
    {
        width: 580px;
    }
</style>
</asp:Content>
<asp:Content ID="Content2" ContentPlaceHolderID="ContentPlaceHolder1" Runat="Server">
    <table align="center">
        <tr>
            <td colspan="6" align="center">
                <asp:Label ID="lblMensaje" runat="server" Text="Se ha presentado un error en la aplicación."></asp:Label>
            </td>
        </tr>
        <tr>
            <td colspan="6"align="center">
                <asp:Label ID="lblOpcion" runat="server" Text="ERROR" Font-Bold="True"></asp:Label>
            </td>
        </tr>
        <tr>
            <td colspan="6" width="90%" align="center">
                <asp:Label ID="lblError" runat="server" Text="ERROR" Font-Bold="True" 
                    Font-Italic="True" Font-Overline="False" Font-Underline="True"></asp:Label>
            </td>
        </tr>
    </table>
</asp:Content>