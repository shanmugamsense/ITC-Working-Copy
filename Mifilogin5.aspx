<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/BC.Master" CodeBehind="Mifilogin5.aspx.vb" Inherits="Soaltee.Mifilogin5" %>

<asp:Content ID="PageContent" ContentPlaceHolderID="PageContentPlaceHolder" runat="server">
    <asp:HiddenField ID="hdurl" runat="server" />
    <asp:HiddenField ID="hdRegPg" runat="server" />
    <asp:HiddenField ID="hdMAC" runat="server" />
    <asp:HiddenField ID="hdRemainingTime" runat="server" />
    <asp:HiddenField ID="hdPlanExpAlert" runat="server" />
    <p class="plan_show">
        <asp:Label ID="lblplan" runat="server"></asp:Label>
    </p>
    <div id="planInfo" runat="server">
        <div id="plan_info">
            <div style="text-align: left; font-weight: bold; padding-left: 10px; padding-top: 0px;">
                Your connection is valid until:<span style="font-weight: bold; padding-left: 5px;">
                <br />
                <asp:Label ID="ExpireyTime" runat="server" Text=""></asp:Label></span></div>
        </div>
        <div id="browsing">
            <img src="images1/anim_arrow.gif" alt="" style="vertical-align: middle;" />&nbsp;
            <a href="" id="Browse" target="browse">Click here to start Internet browsing</a>
        </div>
    </div>
    <div id="renewPlan" runat="server" class="plan_bg">
        <div class="content_bg" align="left" style="font-family: Verdana, Arial, Helvetica, sans-serif;
            font-size: 11px; color: #000; font-weight: bold; text-align: center; padding-left: 0px;
            width: 323px;">
            Business Center Internet Service
            <br />
        </div>
        <div id="tbl_data">
            <table width="65%" border="0" cellspacing="0" class="inner_table_bdr" style="background-color: #DBD2AF;
                font-size: 10px;">
                <tr align="left" class="inner_table_bg">
                    <td height="25" class="ver_head" style="font-size: 10px;">
                        Plan Name
                    </td>
                    <td class="ver_head" style="font-size: 10px;" align="left">
                        &nbsp;
                    </td>
                    <td class="ver_head" style="font-size: 10px;">
                        Rate *
                    </td>
                </tr>
                <tr align="center" style="background-color: #fff" align="left">
                    <td width="184" align="left">
                        One Hour Access
                    </td>
                    <td width="98" align="left">
                        &nbsp;
                    </td>
                    <td width="77" align="left">
                        Rs. 250
                    </td>
                </tr>
                <tr align="left">
                    <td colspan="3" style="background-color: #E5E5E5; font-size: 10px;">
                        <span style="color: #ff0000;">* </span>Taxes extra as applicable
                    </td>
                </tr>
            </table>
        </div>
        <div class="purchase_btn">
            <asp:ImageButton ID="btnPurchase" ImageUrl="images1/purchase_btn.gif" runat="server" />
        </div>
         <asp:Label ID="lblerr1" visible="false" runat="server" Text=""></asp:Label>

    </div>
</asp:Content>
<asp:Content ID="ScriptContent" ContentPlaceHolderID="ScriptContentPlaceHolder" runat="server">
    <script src="PageScript/BcInfo.js" type="text/javascript"></script>
</asp:Content>
