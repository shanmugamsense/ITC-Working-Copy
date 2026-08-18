<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/BC.Master" CodeBehind="Mifilogin4.aspx.vb" Inherits="Soaltee.Mifilogin4" %>

<asp:Content ID="PageContent" ContentPlaceHolderID="PageContentPlaceHolder" runat="server">
    <div>
        <p class="plan_show" style="padding-left: 10px;">
            Complimentary Internet Access
        </p>
        <div class="terms_section">
            <hr />
            <asp:Label ID="lblerror" runat="server" ForeColor="#C00000" CssClass="lbl_error"></asp:Label>
        </div>
        <div style="text-align: left; padding-left: 10px; width: 80%; margin-top: 30px; margin-left: 5em;
            margin-bottom: 30px; font:normal 11px verdana;">
            Please do read and agree to the <a href="Terms.aspx" target="_terms">Terms
                &amp; Conditions</a> before logging on to the service.<br />
            <br />
            <asp:CheckBox ID="chkagree" runat="server" CssClass="chk_box"></asp:CheckBox>
            <span style="font-weight:bold;">I Agree</span>
            <p style="margin-top: 10px; text-align: center;">
                <img id="pleaseWait" src="images1/wait_btn.gif" alt="wait" />
                <asp:ImageButton ID="btnLogin" runat="server" ImageUrl="~/images1/login_btn.jpg" />
            </p>
            <p> <asp:Label ID="lblerr1" CssClass="labl_error" runat="server" Text=""></asp:Label></p>
        </div>
        <hr />
    </div>
</asp:Content>
<asp:Content ID="ScriptContent" ContentPlaceHolderID="ScriptContentPlaceHolder" runat="server">
    <script src="PageScript/MifiLogin.js" type="text/javascript"></script>
</asp:Content>