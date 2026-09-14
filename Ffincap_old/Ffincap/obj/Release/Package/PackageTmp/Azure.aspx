<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="Azure.aspx.vb" Inherits="Ffincap.Azure" Async="true" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css" />
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css" />

    <style>
        .form-container {
            max-width: 500px;
            margin: 40px auto;
            padding: 30px;
            background-color: #f9f9f9;
            border-radius: 16px;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.1);
            font-family: 'Segoe UI', sans-serif;
        }

        .form-container h2 {
            text-align: center;
            margin-bottom: 25px;
            color: #333;
        }

        .form-group {
            margin-bottom: 18px;
        }

        .form-group label {
            display: block;
            font-weight: 600;
            margin-bottom: 6px;
            color: #444;
        }

        .form-control,
        .form-control-file {
            width: 100%;
            padding: 10px;
            border: 1px solid #ccc;
            border-radius: 8px;
            font-size: 14px;
        }

        .btn-primary {
            width: 100%;
            padding: 12px;
            background-color: #0078d4;
            border: none;
            color: #fff;
            font-size: 16px;
            border-radius: 8px;
            cursor: pointer;
            transition: background-color 0.3s ease;
        }

        .btn-primary:hover {
            background-color: #005ea2;
        }

        .error {
            color: #d8000c;
            background-color: #ffd2d2;
            padding: 8px;
            border-radius: 6px;
            font-size: 13px;
            margin-top: 6px;
        }

        .success {
            color: #155724;
            background-color: #d4edda;
            padding: 10px;
            border-radius: 6px;
            font-size: 14px;
            margin-top: 10px;
            display: block;
        }
    </style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="form-container">
        <h2>Subir Archivos PDF a Azure</h2>
        <div class="form-group">
            <label for="ddlEmpresa">Empresa:</label>
            <asp:DropDownList ID="ddlEmpresa" runat="server" CssClass="form-control">
                <asp:ListItem Value="">Seleccione</asp:ListItem>
                <asp:ListItem Value="Talma">Talma</asp:ListItem>
                <asp:ListItem Value="SAI">SAI</asp:ListItem>
                <asp:ListItem Value="QUALA">Quala</asp:ListItem>
                <asp:ListItem Value="Husi">Hospital San Ignacio</asp:ListItem>
                <asp:ListItem Value="DAVITA">Davita</asp:ListItem>
                <asp:ListItem Value="COESCO">COESCO</asp:ListItem>
                <asp:ListItem Value="TUSCANY">Tuscany</asp:ListItem>
                <asp:ListItem Value="PRIMAX">Primax</asp:ListItem>
                <asp:ListItem Value="GM">GM</asp:ListItem>
                <asp:ListItem Value="Zoficol">Zoficol</asp:ListItem>
                <asp:ListItem Value="BANCO CAJA SOCIAL">BANCO CAJA SOCIAL</asp:ListItem>
                <asp:ListItem Value="COLMENA FIDUCIARIA">COLMENA FIDUCIARIA</asp:ListItem>
                <asp:ListItem Value="COLMENA SEGUROS DE VIDA">COLMENA SEGUROS DE VIDA</asp:ListItem>
                <asp:ListItem Value="COLMENA SEGUROS RIESGOS LABORALES">COLMENA SEGUROS RIESGOS LABORALES</asp:ListItem>
                <asp:ListItem Value="FUNDACION SOCIAL">FUNDACION SOCIAL</asp:ListItem>
                <asp:ListItem Value="INVERSORA COLMENA">INVERSORA COLMENA</asp:ListItem>
                <asp:ListItem Value="OMNITEMPUS">OMNITEMPUS</asp:ListItem>
                 <asp:ListItem Value="COLMENA CAPITALIZADORA">COLMENA CAPITALIZADORA</asp:ListItem>
                 <asp:ListItem Value="COLMENA SEGUROS GENERALES">COLMENA SEGUROS GENERALES</asp:ListItem>
                 <asp:ListItem Value="CORPORACION EMPRENDER PAZ">CORPORACION EMPRENDER PAZ</asp:ListItem>
                 <asp:ListItem Value="DECO">DECO</asp:ListItem>
                 <asp:ListItem Value="OMNITEMPUS">OMNITEMPUS</asp:ListItem>
                 <asp:ListItem Value="ENTRE AMIGOS">ENTRE AMIGOS</asp:ListItem>
                 <asp:ListItem Value="FDILCARIBE">FDILCARIBE</asp:ListItem>
                 <asp:ListItem Value="FIDUCIARIA COLMENA FIDEICOMISOS">FIDUCIARIA COLMENA FIDEICOMISOS</asp:ListItem>
                 <asp:ListItem Value="FIDUCIARIA CAJA SOCIAL">FIDUCIARIA CAJA SOCIAL</asp:ListItem>
                 <asp:ListItem Value="FUNDACION EMPRENDER REGION">FUNDACION EMPRENDER REGION</asp:ListItem>
                 <asp:ListItem Value="FUNDACION PARA EL DESARROLLO I">FUNDACION PARA EL DESARROLLO I</asp:ListItem>
                 <asp:ListItem Value="INVERSORA FUNDACION SOCIAL">INVERSORA FUNDACION SOCIAL</asp:ListItem>
                <asp:ListItem Value="PROMOTORA DE INVERSIONES Y COBRANZAS">PROMOTORA DE INVERSIONES Y COBRANZAS</asp:ListItem>
                <asp:ListItem Value="FUNDACION PROJUVENTUD">FUNDACION PROJUVENTUD</asp:ListItem>
            </asp:DropDownList>
        </div>
        <div class="form-group">
            <label for="txtFecha">Fecha:</label>
            <asp:TextBox ID="txtFecha" runat="server" TextMode="Date" CssClass="form-control" />
        </div>
        <div class="form-group">
            <asp:Button ID="btnSubir" runat="server" Text="Subir Archivos"
                OnClick="btnSubir_Click"
                CssClass="btn-primary" />
        </div>
        <asp:Label ID="lblSuccess" runat="server" CssClass="success" Visible="false" />
        <asp:Label ID="lblError" runat="server" CssClass="error" Visible="false" />
    </div>
</asp:Content>
