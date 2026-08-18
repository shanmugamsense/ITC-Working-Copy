<%@ Page Title="" Language="vb" AutoEventWireup="false" 
    CodeBehind="couponlogin1.aspx.vb" Inherits="Soaltee.couponlogin1"  %>

<!DOCTYPE html>
<html lang="en">

<head>
    <meta charset="UTF-8">
    <meta http-equiv="X-UA-Compatible" content="IE=edge">
    <meta name="viewport" content="width=device-width, user-scalable=no">
    <title>Iconic & Award Winning 5 Star Luxury Hotels & Resorts in India - ITC Hotels</title>
    <link href="vendor/bootstrap/css/bootstrap.min.css" rel="stylesheet">
    <link rel="stylesheet" href="css/fonts.css">
    <link rel="stylesheet" href="css/style.css">
    <link rel="stylesheet" href="build/css/intlTelInput.css">
    <link href="images/favicon.svg" type="image/x-icon" rel="shortcut icon">



</head>

<body>
    <div class="wrapper pt-4">
        <div class="login-block row">
            <div class="container">
                <div class="row  justify-content-center">
                    <div class=" col-12 col-xl-5 login-sec">
                        <div class="text-center logo py-1"> <img src="images/logo.png" alt=""> </div>
                        <div class="sec-login create-psw">
                            <div class="w-100 d-inline-block">
<div class="w-100 text-center text-wifi d-inline-block py-3">
                                    <img src="images/wifi-text.png" alt="">
                                </div>                                
<div class="w-100 text-center text-wifi d-inline-block">
                                    <img src="images/access-code.png" alt="">
                                    <p id="s9" runat ="server"  class="text-grey mb-0 mt-1">Please enter your access code below. <br>
                                        To get  access code, please approach the front desk</p>

                                     <p id="s10" runat ="server"  class="text-grey mb-0 mt-1">One Time Password will be sent to<br /> your mobile no. over SMS. 
                     </p>
                                </div>
                                      <Form id="frmlogin" onsubmit="javascript:return validate(this)" method="post" name="frmlogin"    runat="server">
                                    <div class="form-group" id="s60" runat="server" >
                                    <asp:TextBox ID="txtRoomNo"  runat="server" class="form-control numbers1 txtcapital"  placeholder="Access Code"  required ></asp:TextBox>
                                    </div>

                                    <div class="form-group" id="s5"  runat="server" >
                                
                <input id="mobile-id" visible="false" name="phone" type="tel" class="form-control mobile-select  numbers"
                                        maxlength="20" placeholder="Mobile Number" required>
                                         <input type="hidden" id="country_code" runat="server">
                                    </div>
                               
               
                                     <div class="form-group"  id="s3"  runat="server">
                                       

                                          <asp:Button ID="otp" class="btn btn-login1 w-100"  runat="server" Text="Login"  />
                                    </div>

                                      <div class="form-group" id="s2"  runat="server" >
                                    <asp:TextBox ID="txtotp" style="text-transform:uppercase;" runat="server" class="form-control" placeholder="Enter OTP"  required ></asp:TextBox>`
                                    </div>


                                    <div class="form-group"  id="s1"  runat="server">
                                       
                                           <div class="custom-control custom-checkbox d-flex justify-content-between form-group">
                                        <input type="checkbox"  runat="server"  class="custom-control-input numbers2" id="chkIAgree" required>
                                        <label class="custom-control-label form-check-label" for="chkIAgree">I accept
                                            <span class="d-inline-block"><a href="javascript:void()" data-toggle="modal"
                                                    data-target="#exampleModalLong" class="text-white">Terms &
                                                    Conditions</a></span> of use</label>
                                    </div>
                                          <asp:Button ID="btnLogin" class="btn btn-login w-100" Font-Bold="true" runat="server" Text="Login"  />
                                    </div>
                                                                       <div  style="text-align:left;" >    <asp:Label ID="Labelerr"  runat="server" ForeColor ="yellow" Font-Bold="true"   ></asp:Label></div>
                                </form>
                                 <p class="link-target" style="text-align:center;" >

                                          <b  class="text-white"  >In-house Guest</b>
                                    <a  style="text-align:center;"  href="mifilogin.aspx?<%=url%>"> 
                                        Connect with Room Number/First or Last Name</a>


                                </p>

                            </div>
                        </div>

                    </div>
                    <div class="col-12 col-xl-7 banner-sec pr-0 pl-4 d-none d-xl-inline-block">
                        
                        <div id="carouselExampleIndicators" class="carousel slide" data-ride="carousel"
                            data-intervel="5000">
                            <ol class="carousel-indicators">
                                <li data-target="#carouselExampleIndicators" data-slide-to="0" class="active"></li>
                                <li data-target="#carouselExampleIndicators" data-slide-to="1"></li>
                                <li data-target="#carouselExampleIndicators" data-slide-to="2"></li>
                            </ol>
                            <div class="carousel-inner" role="listbox">
                                <div class="carousel-item active">
                                    <img class="d-block img-fluid" src="images/image-1.jpg" alt="First slide">
                                    <div class="carousel-caption d-none d-xl-block">
                                        <div class="banner-text">
                                            <h2>Lancelot Garden : ITC Windsor, Bengaluru</h2>
                                        </div>
                                    </div>
                                    <div class="box-info">
                                        <h2>Now Open</h2>
                                        <p>An exempler in sustainablity – <br> World’s first twelve LEED Carbon <br> certified Hotels</p>
                                        <a href="https://www.itchotels.com/in/en/responsible-luxury/sustainability?utm_source=print&utm_medium=print&utm_campaign=HQ%7CGUESTWIFIRL%7CNT" target="_blank" class="btn"><strong>Know More</strong></a>
                                    </div>
                                </div>
                                <div class="carousel-item">
                                    <img class="d-block img-fluid" src="images/image-2.jpg" alt="First slide">
                                    <div class="carousel-caption d-none d-xl-block">
                                        <div class="banner-text">
                                            <h2>Welcomhotel Hamsa : Welcomhotel by ITC Hotels Hamsa, Manali</h2>
                                        </div>                                        
                                    </div>
                                    <div class="box-info">
                                        <h2>Now Open</h2>
                                        <p>Welcomhotel Hamsa Manali - a pristine <br> Himalayan getaway with panaronic <br> views of the dhauladhar range.</p>
                                        <a href="https://www.itchotels.com/in/en/welcomhotelhamsa-manali?utm_source=print&utm_medium=print&utm_campaign=HQ%7CGUESTWIFIWHM%7CNT" target="_blank" class="btn"><strong>Know More</strong></a>
                                    </div>
                                </div>
                                <div class="carousel-item">
                                    <img class="d-block img-fluid" src="images/image-3.jpg" alt="First slide">
                                    <div class="carousel-caption d-none d-xl-block">
                                        <div class="banner-text">
                                            <h2>Goa has a new Storii</h2>
                                        </div>                                        
                                    </div>
                                    <div class="box-info">
                                        <h2>Now Open</h2>
                                        <p>Introducing Storii Moira Riviera, Now <br>open in North Goa</p>
                                        <a href="https://www.itchotels.com/in/en/storiimoira-goa" target="_blank" class="btn"><strong>Know More</strong></a>
                                    </div>
                                </div>
                            </div>

                        </div>
                        <div class="col-12 p-0">
                            <div class="brand-logo">
                               <a href="https://www.itchotels.com/in/en" target="_blank" rel="noopener noreferrer"><img src="images/group-logo.png" alt=""></a>
                            </div>
                        </div>
                        <div class="d-none d-xl-flex pt-3">
                            <div class="col-6">
                                <div class="d-flex print-sec">
                                    <span> <a href="javascript:void()" data-toggle="modal" data-target="#exampleModalfaq"><img src="images/help.png"
                                                alt="">FAQ</a></span>
                                    <span><a href="javascript:void()" data-toggle="modal" data-target="#exampleModalprint"><img
                                                src="images/print.png" alt="">Print Service</a></span>
                                </div>
                            </div>
                            
                            <div class="col-6  align-self-end pr-0">
                                <div class="micro-logo text-right mt-3 mt-xl-0">
                                    powered by <img src="images/microsense.png" alt="">
                                </div>
                            </div>
                        </div>    
                    </div>
                </div>

            </div>
        </div>
        <div class="row footer align-items-center d-flex d-xl-none">
            <div class="container">
                <div class="row align-items-center justify-content-md-end">
                    <div class="col-12 col-xl-2 section-one">
                        <div class="d-flex print-sec">
                            <span> <a href="javascript:void()" data-toggle="modal" data-target="#exampleModalfaq"><img src="images/help.png" alt="">FAQ</a></span>
                            <span><a href="javascript:void()" data-toggle="modal" data-target="#exampleModalprint"><img src="images/print.png" alt="">Print Service</a></span>
                        </div>
                    </div>
                    <div class="col-12 col-xl-8 d-inline-block d-xl-none section-two p-0">
                        <div class="brand-logo">
              <a href="https://www.itchotels.com/in/en" target="_blank" rel="noopener noreferrer"><img src="images/group-logo.png" alt=""></a>
                        </div>
                    </div>
                    <div class="col-12 col-xl-3 micro-logo-col  align-self-end section-three">
                        <div class="micro-logo text-center mt-2 mt-xl-0">
                            powered by <img src="images/microsense.png" alt="">
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <!-- Modal -->
    <div class="modal fade" id="exampleModalLong" tabindex="-1" role="dialog" aria-labelledby="exampleModalLongTitle"
        aria-hidden="true">
        <div class="modal-dialog" role="document">
            <div class="modal-content">
                <div class="modal-header">
                    <h6 class="modal-title" id="exampleModalLongTitle"> <strong> Terms and Condition</strong></h6>
                    <button type="button" class="close" data-dismiss="modal" aria-label="Close">
                        <span aria-hidden="true">&times;</span>
                    </button>
                </div>
                <div class="modal-body">
                    <div class="terms_info">

                       <p style="margin-top: 10px;">
           Welcome to the Guest Internet Access Services (“Services”) of ITC Hotels.
            <br />
           
        </p>
        <p>
            <strong><u>TERMS & CONDITIONS FOR USE OF GUEST INTERNET SERVICES</u>
                <br />
              
            </strong>
        </p>
        <p>
            This Service is provided by one or more third party service providers (collectively, “Vendors”) in conjunction with ITC Limited and its Hotels (“ITC”). By checking on the ‘I Agree’ & clicking on the login button in the Hotel’s Guest Internet Log in page, you, (the “User”) will be deemed to have read, understood, accepted and agreed to being bound by the terms and conditions ("Terms and Conditions") set forth below and authorize this Hotel to provide the Services. These Terms and Conditions must be read in conjunction with any other applicable terms and conditions governing the use of the Services and which may be incorporated, added, amended, supplemented any time herein after and/or which already stands incorporated. 
            <br />
            <br />
        </p>


 <p>
            These Terms and Conditions are subject to revision from time to time at our sole discretion. 
            <br />
            <br />
        </p>


<p>
            If you do not accept these Terms and Conditions, you must refrain from using the Services. If you do not agree to be bound by the Terms and Conditions, we will be under no obligation to provide you with the services. 
            <br />
            <br />
        </p>


        <strong>1. Customer Login System</strong>
        <br />
        <br />
        <p>
            The Hotel Guest Internet System (Wired or Wireless) system is activated to allow access only to the Hotel’s official websites. You will have to be authenticated to access the Internet through the customer login system as appropriate for the plan you have purchased.
            <br />
            <br />
        </p>
        <strong>2. Computer Equipment &amp; devices</strong>
        <br />
        <br />
        <p>
          2.1 Use of any personal pen drives or other data storage and transfer devices in the Business Centre is subject to permission from the Hotel Business Centre staff and after due Antivirus and Anti-Worm checks and other security checks have been made. 
            <br />
            <br />
        </p>
        <p>
           2.2 Once you purchase the Services,  you will be provided with a secure username and password and may also be provided with a user manual that contains instructions for setting up and using the Services. The credentials provided, if installed and/or used properly, allows you to access and use the Services. You represent and agree that you have reviewed the credentials in the personal devices in which the Services may be used, meets these minimum requirements. 
            <br />
            <br />
        </p>
        <p>
          2.3 In case you use your personal Internet enabled devices to connect to the Internet using customer login system, you are advised to use appropriate security measures such as a VPN connection, personal, for the purposes of your own protection and privacy, you are advised to install a firewall or other electronic security measures when accessing the internet. Likewise, protection from viruses, worms, malware, trojan horses, and other code with destructive properties is your sole responsibility. More information on how you can protect yourself is publicly available on the world wide web. Please note that we do not endorse any of such protective products or services and do not make any representations or warranties regarding their effectiveness or compatibility with this service.
            <br />
            <br />
        </p>


    <p>
         2.4 ITC shall not be responsible for any loss of any data or deterioration of performance in the device used to access the Services. ITC shall also be not liable to any damages caused to the user devices, if any while using the Services. The User agrees not to seek any claim from ITC for any and all losses, damage, costs and expenses, direct or indirect, however incurred due to access of the Services by the user device.
            <br />
            <br />
        </p>


        
      
        <strong>3. Services</strong>
        <br />
        <br />
        <p>
           Services provided are intended to be used by you only. not attempt to interfere with service to any user, host, or network ("denial of service attacks"). This includes, but is not limited to, "flooding" of networks, deliberate attempts to overload a service, and attempts to "crash" a host. 
            <br />
            <br />
        </p>

  <p>
          3.1 You shall not use any kind of program/script/command, spiders, robots or send messages of any kind, designed to interfere with a user's terminal session, via any means, locally or by the Internet. 
            <br />
            <br />
        </p>

  <p>
          3.2 You agree not to run any servers in conjunction with the Services, including but not limited to, electronic mail, NAT, DHCP and DNS servers. In the event any User attempts to utilize a server on the network, ITC may, at its sole discretion, increase the fees associated with the Services, or terminate the Services.  
            <br />
            <br />
        </p>




        <strong>4. System and Network Security</strong>
        <br />
        <br />
        <p>
           You understand that there are certain security risks to use of the Service through both wired & wireless networks. We are committed to maintaining a public network for ease of use and make no guarantees or representations regarding the security of our network. We recommend the use of personal firewall software and a VPN client to attach to private networks. 
            <br />
            <br />
        </p>
       
        <strong>5. Breach of the Terms and Conditions </strong>
        <br />
        <br />
        <p>
            ITC shall investigate any misconduct / suspected breach of the agreement by you, and reserve the right to take such steps including suspension or withdrawal of the Service with immediate effect and without notice to you. 
            <br />
            <br />
        </p>
       
       
       
        <strong>6. Disclaimer</strong>
        <br />
        <br />
        <p>
           6.1 You acknowledge that use of the Service is at your own risk and the Hotel assumes no liability on the account of the same. The Service is provided on an "as-available" basis, and to the fullest extent permitted by law, we hereby exclude all and any warranties or conditions of any kind whether express or implied, in respect of the Service and any content or data obtained or downloaded from it.  ITC expressly disclaims all warranties and conditions of any kind, whether express or implied, including, but not limited to, implied warranties of merchantability and fitness for a particular purpose.
            <br />
            <br />
        </p>
        <p>
           6.2 We do not warrant that the Service will be uninterrupted, timely, high speed, secure or error-free or virus-free at all times or will meet your requirements; and we are not responsible for the security, integrity, accuracy or completeness of any information that you transmit or receive while using the Service. 
            <br />
            <br />
        </p>
       
        <strong>7. IP Addresses </strong>
        <br />
        <br />
        <p>
           IP addresses are normally assigned on a dynamic basis and there is little or no assurance that you will be assigned the same (or even similar) IP address between sessions. 
            <br />
            <br />
        </p>
        <strong>8. User Complaint Resolution </strong>
        <br />
        <br />
        <p>
          In order to resolve a complaint regarding the Services or to receive further information regarding the use of the Services, User should contact the Hotel’s WelcomAssistance by dialling ‘6’ from his/her room. 
            <br />
            <br />
        </p>
       
        <strong>9. Additional Terms and Conditions </strong>
        <br />
        <br />
        <p>
           Additionally, our web site may contain links to web sites operated by other third parties other than us. Such links are provided for your convenience only. We do not control such Web sites and is not responsible for their contents. Our inclusion of links to such Web sites does not imply any endorsement of the material on such Web sites or any association with their operators. 
            <br />
            <br />
        </p>
        <strong>10. Limitation of Liability</strong>
        <br />
        <br />
        <p>
           To the fullest extent permitted by applicable law, under no circumstances, including, but not limited to, negligence, shall ITC be liable for any direct, indirect, incidental, special or consequential damages, including, but not limited to, damages for loss of profits, use, data or other intangibles, even if they have been advised of the possibility of such damages, that result from the use or the inability to use this Service, from any changes to this Service, or from unauthorized access to or alteration of your transmissions or data. You specifically agree that ITC are not responsible or liable to you or anyone else for any threatening, defamatory, obscene, offensive, tortious, or illegal conduct of yours or of any other party or any infringement of another’s rights, including intellectual property rights, arising on, from, or in connection with this Service. You are solely responsible for your own conduct in using this Service and will indemnify and hold harmless ITC from any claims, liability, damages or costs that result from your conduct in using this Service. If you are dissatisfied with this Service, the materials available on or through this Service, or with any provisions in this legal notice, your sole and exclusive remedy is to discontinue using this Service.
            <br />
            <br />
        </p>
        <strong>11. Privacy</strong>
        <br />
        <br />
        <p>
          ITC respects the privacy of all Users of this Service. This Service does not correlate the User of the service with the sites visited or content viewed. We do record the room number of the User for billing purposes. The record of a specific name associated with that room number is stored in a separate database to protect the privacy of the User. A log of all usage activity relating to this Service is maintained for system performance and maintenance purposes and system security requirements. At some Hotels, we provide Users the ability to print documents or web pages while using this Service. While we take reasonable measures to secure the printer, because it is a shared printer, we cannot ensure others may not see a document you print. ITC will only disclose usage information without your permission when required by law, or in good faith belief that such action is necessary to investigate or protect against harmful activities to our guests, visitors, associates, or property (including this Service), or to others. 
            <br />
            <br />
        </p>
      
        <strong>12. Entire Agreement</strong>
        <br />
        <br />
        <p>
            This document shall be read in conjunction with and be supplemented by the guest registration card which is already signed by you. Notwithstanding anything mentioned in this document, in case of any conflict the terms in the guest registration card shall prevail and be binding on the parties. 
        </p>
       
        <strong>13. Assignment</strong>
        <br />
        <br />
        <p>
           All of the Terms and Conditions shall be binding upon, inure to the benefit of, and be enforceable by the User alone. Except as specifically stated herein, neither these Terms and Conditions nor any of the rights, interests or obligations of User or Hotel shall be assigned or delegated without the prior written consent. Any unauthorized assignment or delegation shall be void.
        </p>
        <p>
           Notwithstanding the foregoing, ITC may assign or otherwise transfer its rights and obligations to any affiliate (whether by purchase of stock or assets, merger, operation of law, or otherwise) of that portion of its business related to the subject matter hereof. 
            <br />
            <br />
        </p>
        <strong>14. Severability </strong>
        <br />
        <br />
        <p>
            In the event that it is determined by a court of competent jurisdiction as a part of a final non-appealable judgment that any provision of these Terms and Conditions (or part thereof) is invalid, illegal, or otherwise unenforceable, such provision will be enforced as nearly as possible in accordance with the stated intention of the parties, while the remainder of the Terms and Conditions will remain in full force and effect. 
            <br />
            <br />
        </p>
        <strong>15. Indemnification</strong>
        <br />
        <br />
        <p>
           You shall indemnify and hold us harmless against any and all claims, losses, damages and liabilities sustained by the Hotel resulting from, rising out of, or connected with any breach of, or non-fulfilment of any representation, warranty, covenant or agreement made by or other obligation of User contained in these Terms and Conditions. 
            <br />
            <br />
        </p>
        <strong>16. . Venue/Choice of Law </strong>
        <br />
        <br />
        <p>
           All disputes, whether arising out of, or incidental to stay at the Hotel, directly or indirectly, or through any Franchisor, agent etc, shall be a subject matter of dispute between User and ITC only and shall be subject to the exclusive jurisdiction of appropriate courts at Gurugram, India. 
            <br />
            <br />
        </p>
        
                    </div>
                </div>

            </div>
        </div>
    </div>

    <div class="modal fade" id="exampleModalfaq" tabindex="-1" role="dialog" aria-labelledby="exampleModalLongTitle"
        aria-hidden="true">
        <div class="modal-dialog modal-lg" role="document">
            <div class="modal-content">
                <div class="modal-header">
                    <!-- <h6 class="modal-title" id="exampleModalLongTitle"> <strong> Terms and Condition</strong></h6> -->
                    <button type="button" class="close" data-dismiss="modal" aria-label="Close">
                        <span aria-hidden="true">&times;</span>
                    </button>
                </div>
                <div class="modal-body">
                    <iframe src="faq.aspx" width="100%" id="print_frame" class="vh-80"
                        frameborder="0" allow="fullscreen" allowfullscreen></iframe>
                </div>
    
            </div>
        </div>
    </div>
    <div class="modal fade" id="exampleModalprint" tabindex="-1" role="dialog" aria-labelledby="exampleModalLongTitle"
        aria-hidden="true">
        <div class="modal-dialog modal-lg" role="document">
            <div class="modal-content">
                <div class="modal-header">
                    <!-- <h6 class="modal-title" id="exampleModalLongTitle"> <strong> Terms and Condition</strong></h6> -->
                    <button type="button" class="close" data-dismiss="modal" aria-label="Close">
                        <span aria-hidden="true">&times;</span>
                    </button>
                </div>
                <div class="modal-body">
                    <iframe src="http://<%=serverip%>/printservice/upload.aspx" width="100%" id="print_frame" class="vh-80"
                        frameborder="0" allow="fullscreen" allowfullscreen></iframe>
                </div>
    
            </div>
        </div>
    </div>
    <!-- Bootstrap core JavaScript -->
    <script src="js/jquery.min.js"></script>
    <script src="vendor/bootstrap/js/bootstrap.bundle.min.js"></script>
    <script src="build/js/intlTelInput.js"></script>
    <script src="js/support.js"></script>

     <script>
        $(document).ready(function () {
            $('[data-toggle="tooltip"]').tooltip();

 $(".btn-login").attr("disabled", true);
            $('#chkIAgree').click(function () {
                if ($(this).is(':checked'))
                    $(".btn-login").attr("disabled", false);
                else
                    $(".btn-login").attr("disabled", true);
            });


$('.txtcapital').keyup(function () {

                $(this).val($(this).val().toUpperCase());

});


            $('.numbers').keypress(function (e) {

                var charCode = (e.which) ? e.which : event.keyCode

                if (String.fromCharCode(charCode).match(/[^0-9]/g))

                    return false;

            });   



    $('.numbers1').keypress(function (e) {

                var charCode =  (e.which) ? e.which : event.keyCode

                if (String.fromCharCode(charCode).match(/[^A-Z' a-z '0-9/'-.]/g))

                    return false;

            });   




 
            // $('.numbers').keyup(function () {
            //     this.value = this.value.replace(/[^0-9\.]/g, '');
            // });
            //comment the following line out to see page move on click
            // $('a[data-toggle="tooltip"]').click(function (e) { e.preventDefault() })
        })
    </script>




       
    <script type="text/javascript">

      $(document).ready(function () {

    // var input = document.querySelector("#mobile-id");
    // window.intlTelInput(input, {
    //     // allowDropdown: false,
    //     // autoHideDialCode: false,
    //     autoPlaceholder: "off",
    //     // dropdownContainer: document.body,
    //     // excludeCountries: ["us"],
    //     // formatOnDisplay: false,
    //     // geoIpLookup: function(callback) {
    //     //   $.get("http://ipinfo.io", function() {}, "jsonp").always(function(resp) {
    //     //     var countryCode = (resp && resp.country) ? resp.country : "";
    //     //     callback(countryCode);
    //     //   });
    //     // },
    //     // hiddenInput: "full_number",
    //     initialCountry: "in",
    //     // localizedCountries: { 'de': 'Deutschland' },
    //     nationalMode: true,
    //     // onlyCountries: ['us', 'gb', 'ch', 'ca', 'do'],
    //     // placeholderNumberType: "MOBILE",
    //     // preferredCountries: ['cn', 'jp'],
    //     separateDialCode: true,
    //     utilsScript: "build/js/utils.js",
    // });



    var select_code = $('.iti__selected-dial-code').text()
    $('#country_code').val(select_code)

    $('.iti__selected-dial-code').bind('DOMSubtreeModified', function () {
        //console.log($('.iti__selected-dial-code').text());
        $('#country_code').val($('.iti__selected-dial-code').text())
    });


});
        </script>
    
    
    
    
    
    
    <%--<script>
        $(document).ready(function () {
            $('[data-toggle="tooltip"]').tooltip();


            $('.numbers').keypress(function (e) {

                var charCode = (e.which) ? e.which : event.keyCode

                if (String.fromCharCode(charCode).match(/[^0-9]/g))

                    return false;

            });    
            // $('.numbers').keyup(function () {
            //     this.value = this.value.replace(/[^0-9\.]/g, '');
            // });
            //comment the following line out to see page move on click
            // $('a[data-toggle="tooltip"]').click(function (e) { e.preventDefault() })
        })
    </script>--%>

 


</body>

</html>

