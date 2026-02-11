sap.ui.define([
  "sap/ui/core/mvc/Controller",
  "sap/m/Dialog",
  "sap/ui/unified/FileUploader",
  "sap/m/Button",
  "sap/m/ButtonType",
  "sap/m/MessageToast",
  "sap/m/MessageBox"

], function (Controller, Dialog, FileUploader, Button, ButtonType, MessageToast, MessageBox) {
  "use strict";

  return Controller.extend("project8.controller.View1", {
    onInit: function () {
      var sImageUrl = sap.ui.require.toUrl("project8") + "/img/Autodesk.jpg";
      this._templates = {
        template1: `
      <!DOCTYPE html>
              <html lang="en" dir="auto" xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
              <head>
              <!--[if !mso]><!-->
              <meta http-equiv="X-UA-Compatible" content="IE=edge">
              <!--<![endif]-->
              <meta name="viewport" content="width=device-width, initial-scale=1">
                <title>Autodesk Quarterly News</title>
                <style>
                #outlook a { padding:0; }
                  body { font-family: Calibri, Arial, Helvetica, sans-serif; margin: 0; padding: 0; background: #fff; color: #000; }
                  img {display:block;border:0;max-width:100%; height:auto;line-height:100%; outline:none;text-decoration:none;-ms-interpolation-mode:bicubic; width="600"; height="399";}
                  .container { max-width: 600px; margin: auto; border: 1px solid #ccc; }
                  .header { background: #000; display: flex; height: 180px; border-top: 6px solid #FFFF00; padding: 10px; gap: 10px; color: #fff; }
                  .header-left { width: 45%; display: flex; flex-direction: column; justify-content: center; }
                  .header-right { width: 55%; }
                  .header-right img { width: 100%; height: 100%; object-fit: cover; }
                  .title-strip { background: #FFFF00; color: #000; font-size: 13px; font-weight: bold; padding: 4px; display: inline-block; }
                  .subtitle, .team { font-size: 12px; font-weight: bold; }
                  .hello-message { font-size: 16px; font-weight: bold; text-align: left; padding: 15px 20px; }
                  .section-title { background: #000; color: #fff; font-size: 14px; font-weight: bold; padding: 6px 12px; border-top: 6px solid #FFFF00; }
                  .label { font-weight: bold; }
                  table { width: 100%; border-collapse: collapse; margin: 0 0; }
                  th, td {padding: 10px; text-align: left; font-size: 12px; }
                  th { background: #000; color: #fff; border-top: 4px solid #FFFF00; }
                  .footer { background: #000; color: #fff; text-align: center; padding: 30px; font-size: 12px; border-top: 4px solid #FFFF00; }
                  .footer a { color: #FFFF00; }
                </style>
              <!--[if mso]>
            <noscript>
            <xml>
            <o:OfficeDocumentSettings>
              <o:AllowPNG/>
              <o:PixelsPerInch>96</o:PixelsPerInch>
            </o:OfficeDocumentSettings>
            </xml>
            </noscript>
            <![endif]-->
            <!--[if lte mso 11]>
            <style type="text/css">
              .mj-outlook-group-fix { width:100% !important; }
            </style>
            <![endif]-->
            
            
            <style type="text/css">
              @media only screen and (min-width:480px) {
                .mj-column-px-600 { width:600px !important; max-width: 600px; }
                .mj-column-px-300 { width:300px !important; max-width: 300px; }
              }
            </style>
            <style media="screen and (min-width:480px)">
              .moz-text-html .mj-column-px-600 { width:600px !important; max-width: 600px; }
              .moz-text-html .mj-column-px-300 { width:300px !important; max-width: 300px; }
            </style>
            
            <style type="text/css">

            @media only screen and (max-width:479px) {
              table.mj-full-width-mobile { width: 100% !important; }
              td.mj-full-width-mobile { width: auto !important; }
            }
          
            </style>
                <style type="text/css">
              p,
              h1,
              h2,
              h3 {
                font-size: inherit;
                margin: inherit;
              }
                

              .hide-on-mobile {
                display: table !important;
              }

              .show-on-mobile {
                display: none !important;
              }

              @media only screen and (max-width: 480px) {
                .hide-on-mobile {
                  display: none !important;
                }
              
                .show-on-mobile {
                  display: table !important;
                  width: 100% !important;
                }
              }

              @media only screen and (max-width: 480px) {
                .table-element {
                  overflow-x: auto;
                  max-width: 480px;
                }

                .mj-outlook-group-fix {
                  max-width: unset;
                  overflow-x: unset;
                }

                .table-element table {
                  width: 600px;
                  font-size: 14px;
                }

                img {
                  height: auto !important;
                  max-height: inherit !important;
                }
              }
            </style>
            
            <meta name="x-apple-disable-message-reformatting">
          <!-- </meta> --><!-- </meta> --><!-- </meta> --><!-- </meta> -->
          </head>
              <body style="margin:0;padding:0;word-spacing:normal;background-color:#ffffff;">
                <div id="editor2" style="margin:0;padding:0;width:100%;background-color:#ffffff;text-align:center;">

            <!--[if mso]>
            <style type="text/css">
              body, table, td { font-family: Calibri, Arial, Helvetica, sans-serif; !important; }
              img { -ms-interpolation-mode:bicubic; }
            </style>
            <![endif]-->
            <center style="width:100%;background:#ffffff;">
            <!--[if mso]>
            <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td align="center">
            <![endif]-->

            <div style="margin:0 auto; max-width:600px;">
              <table role="presentation" cellpadding="0" cellspacing="0" border="0" align="center" width="600" style="width:600px; max-width:600px; margin:0 auto; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">

                <tbody>
                <tr>
                  <td align="center" style="padding:0;">

                    <!-- FIXED 600px CONTAINER -->
                    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">
                      
                      <tbody><tr>
                        <td style="background:#000000; border-top:6px solid #FFFF00; padding:0;">

                          <!-- HEADER ROW -->
                          <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse;">
                            <tbody>
                              <tr>  
                              <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                              <!-- Logo -->
                              <img
                                src="data:image/jpeg;base64,/9j/4AAQSkZJRgABAQEAeAB4AAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCACwAw0DASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD8qqKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACivQvgn8AfHn7Q3itPD/gTw9c61dgqZ51Gy3tEJ+/NKflRevU5OMAE8V+v/wCyX/wSr8B/A/7H4h8em2+IHjSPbIizRE6ZZOOf3UTD96wP8cg7AhFIzQB+fn7Jv/BNT4j/ALSX2PXNVjfwP4Ekw41fUIT594n/AE7QHBcEf8tG2pzkFiMV9gf8OQ/A/wD0UvxB/wCAUFfpSOOBwKWgD81f+HIfgf8A6KX4g/8AAKCj/hyH4H/6KX4g/wDAKCv0qooA/NX/AIch+B/+il+IP/AKCq2qf8EQfCjadcjTvidrMd/sPkNdafE8QfHG4KwOPoa/TOigD+Vu6t3s7maCUYkicowBzyDg1HWh4i/5GDU/+vqX/wBDNZ9ABRRRQAUUUUAFfon+x7/wSs0/9ob4G6T4/wDFHizVPDk2rzzNZWdnbRuDao3lrIxfnLMshHbbtPevhT4XfD7Uvix8RvDXg3SFzqOuahDYQtjIQyOFLt/sqCWPsDX9M3gnwjpvw/8AB+h+GdHh8jStHsobC1j/ALsUSBFz74Uc0Afnf/w5D8D/APRS/EH/AIBQUf8ADkPwP/0UvxB/4BQV+lVFAH8937d37Hjfse/EbRdHstUutd8P6zp/2uz1G6iWNzKjlZoiF4yv7tuO0i180V+7f/BVz4H/APC2f2W9Q12zt/N1rwXN/bMLKPmNsBtukz2URkSH/rgK/CSgAooooA/XDQf+CKfgnVtD06+f4ka/G91bxzlFsoMKWUNgfnV7/hyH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oAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooA//2Q=="
                                alt="Autodesk"
                                width="140"
                                height="30"
                                border="0"
                                padding-left="5"
                                style="display:block;width:140px;height:30px !important;border:0;outline:none;padding-left:5px;text-decoration:none; -ms-interpolation-mode:bicubic;"
                              />
                            </td>

                            </tr>
                              <tr>
                                  <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                                  <!-- Logo -->
                                  <img class="ImgAutodesk" id="logoImgTemp1" src="{{IMAGE_SRC}}" alt="Autodesk" width="600" height="280"
                                  style="display:block;width:600px;height:280px;border:0;outline:none;text-decoration:none;-ms-interpolation-mode:bicubic;" />
                                </td>

                                </tr>
                                  <tr>
                                    <td align="right" valign="middle" style="padding:5px 12px 8px 12px; color:#ffffff; font-size:14px; font-weight:bold; text-align:right;">
                                      GET - Business Systems Engineering
                                    </td>
                                  </tr>
                                </tbody>
                                </table>
                              </td>
                            </tr>

                             <tr>
                              <td>
                                <div class="EditContent" style="font-family: Calibri, Arial, Helvetica, sans-serif; font-size:11px;">

                                  <!-- EMAIL BODY (can remove tag, content remains) -->
                                  <div class="email-body">

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p>Hi All,</p></span>
                                    </div>

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p class="editable-placeholder" contenteditable="true" data-placeholder="Compose your email content here" 
                                        style="margin:0;
                                        font-family:Calibri,Arial,Helvetica,sans-serif;
                                        font-size:11px;
                                        color:#000000;">&nbsp; &nbsp; &nbsp; &nbsp; &nbsp; &nbsp; {Compose your email content here}</p></span>
                                    </div>

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p>Thanks & Regards,<br>{Your Name}</p></span>
                                    </div>
                                  </div>

                                </div>
                              </td>
                            </tr>
                            <tr>
                              <td style="padding:8px 8px 8px 8px; background:#d1d1e0;">
                                <div style="font-size:14px;font-family:Calibri,Arial,Helvetica,sans-serif;font-weight:bold;margin:6px 0 6px 0; padding:0;">
                                  What's New
                                </div>
                                <ul style="margin:0; padding:0 0 0 18px; mso-padding-alt:0 0 0 18px;">
                                  <li style="margin:0; padding:0; mso-margin-top-alt:0; mso-margin-bottom-alt:0; line-height:16px;">
                                    {Latest updates}
                                  </li>
                                </ul>
                              </td>
                            </tr>
                            
                            <tr>
                              <td bgcolor="#000000" style="padding: 20px; text-align: center; border-bottom: 6px solid #FFFF00; font-family: Arial, sans-serif; font-size: 12px; color: #ffffff;">
                                  © Autodesk | <a href="https://share.autodesk.com/sites/LegalTopicsToolkits/Shared%20Documents/Global%20Privacy%20Policy/Autodesk%20Global%20Privacy%20Policy_final.pdf" style="color: #ffffff; text-decoration: underline;">Privacy Policy</a><br>
                                  Contact: <span style="color: #FFFF00; font-weight: bold;">Team Pyramid - ESAE.Finance.Team.Pyramid@autodesk.com</span>
                              </td>
                          </tr>

                          </tbody>
                        </table>
                         
                        </td>
                        </tr>
                        </tbody>
                        </table>
                        <!--[endif]---->                 
                  </div>

            <!--[if mso]>
                </td>
              </tr>
            </table>
            <![endif]-->
          </center>


          </div>
              
          <!-- END: Body wrapper DIV -->
        </body>

              </html>
              ` ,
      template2: `
          <!DOCTYPE html>
              <html lang="en" dir="auto" xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
              <head>
              <!--[if !mso]><!-->
              <meta http-equiv="X-UA-Compatible" content="IE=edge">
              <!--<![endif]-->
              <meta name="viewport" content="width=device-width, initial-scale=1">
                <title>Autodesk Quarterly News</title>
                <style>
                #outlook a { padding:0; }
                  body { font-family: Calibri, Arial, Helvetica, sans-serif; margin: 0; padding: 0; background: #fff; color: #000; }
                  img {display:block;border:0;max-width:100%; height:auto;line-height:100%; outline:none;text-decoration:none;-ms-interpolation-mode:bicubic; width="600"; height="399";}
                  .container { max-width: 600px; margin: auto; border: 1px solid #ccc; }
                  .header { background: #000; display: flex; height: 180px; border-top: 6px solid #FFFF00; padding: 10px; gap: 10px; color: #fff; }
                  .header-left { width: 45%; display: flex; flex-direction: column; justify-content: center; }
                  .header-right { width: 55%; }
                  .header-right img { width: 100%; height: 100%; object-fit: cover; }
                  .title-strip { background: #FFFF00; color: #000; font-size: 13px; font-weight: bold; padding: 4px; display: inline-block; }
                  .subtitle, .team { font-size: 12px; font-weight: bold; }
                  .hello-message { font-size: 16px; font-weight: bold; text-align: left; padding: 15px 20px; }
                  .section-title { background: #000; color: #fff; font-size: 14px; font-weight: bold; padding: 6px 12px; border-top: 6px solid #FFFF00; }
                  .label { font-weight: bold; }
                  table { width: 100%; border-collapse: collapse; margin: 0 0; }
                  th, td {padding: 10px; text-align: left; font-size: 12px; }
                  th { background: #000; color: #fff; border-top: 4px solid #FFFF00; }
                  .footer { background: #000; color: #fff; text-align: center; padding: 30px; font-size: 12px; border-top: 4px solid #FFFF00; }
                  .footer a { color: #FFFF00; }
                </style>
              <!--[if mso]>
            <noscript>
            <xml>
            <o:OfficeDocumentSettings>
              <o:AllowPNG/>
              <o:PixelsPerInch>96</o:PixelsPerInch>
            </o:OfficeDocumentSettings>
            </xml>
            </noscript>
            <![endif]-->
            <!--[if lte mso 11]>
            <style type="text/css">
              .mj-outlook-group-fix { width:100% !important; }
            </style>
            <![endif]-->
            
            
            <style type="text/css">
              @media only screen and (min-width:480px) {
                .mj-column-px-600 { width:600px !important; max-width: 600px; }
                .mj-column-px-300 { width:300px !important; max-width: 300px; }
              }
            </style>
            <style media="screen and (min-width:480px)">
              .moz-text-html .mj-column-px-600 { width:600px !important; max-width: 600px; }
              .moz-text-html .mj-column-px-300 { width:300px !important; max-width: 300px; }
            </style>
            
            <style type="text/css">

            @media only screen and (max-width:479px) {
              table.mj-full-width-mobile { width: 100% !important; }
              td.mj-full-width-mobile { width: auto !important; }
            }
          
            </style>
                <style type="text/css">
              p,
              h1,
              h2,
              h3 {
                font-size: inherit;
                margin: inherit;
              }
                

              .hide-on-mobile {
                display: table !important;
              }

              .show-on-mobile {
                display: none !important;
              }

              @media only screen and (max-width: 480px) {
                .hide-on-mobile {
                  display: none !important;
                }
              
                .show-on-mobile {
                  display: table !important;
                  width: 100% !important;
                }
              }

              @media only screen and (max-width: 480px) {
                .table-element {
                  overflow-x: auto;
                  max-width: 480px;
                }

                .mj-outlook-group-fix {
                  max-width: unset;
                  overflow-x: unset;
                }

                .table-element table {
                  width: 600px;
                  font-size: 14px;
                }

                img {
                  height: auto !important;
                  max-height: inherit !important;
                }
              }
            </style>
            
            <meta name="x-apple-disable-message-reformatting">
          <!-- </meta> --><!-- </meta> --><!-- </meta> --><!-- </meta> -->
          </head>
              <body style="margin:0;padding:0;word-spacing:normal;background-color:#ffffff;">
                <div id="editor1" style="margin:0;padding:0;width:100%;background-color:#ffffff;text-align:center;">

            <!--[if mso]>
            <style type="text/css">
              body, table, td { font-family: Calibri, Arial, Helvetica, sans-serif; !important; }
              img { -ms-interpolation-mode:bicubic; }
            </style>
            <![endif]-->
            <center style="width:100%;background:#ffffff;">
            <!--[if mso]>
            <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td align="center">
            <![endif]-->

            <div style="margin:0 auto; max-width:600px;">
              <table role="presentation" cellpadding="0" cellspacing="0" border="0" align="center" width="600" style="width:600px; max-width:600px; margin:0 auto; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">

                <tbody>
                <tr>
                  <td align="center" style="padding:0;">

                    <!-- FIXED 600px CONTAINER -->
                    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">
                      
                      <tbody><tr>
                        <td style="background:#000000; border-top:6px solid #FFFF00; padding:0;">

                          <!-- HEADER ROW -->
                          <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse;">
                            <tbody>
                              <tr>  
                              <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                              <!-- Logo -->
                              <img
                                src="data:image/jpeg;base64,/9j/4AAQSkZJRgABAQEAeAB4AAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCACwAw0DASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD8qqKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACivQvgn8AfHn7Q3itPD/gTw9c61dgqZ51Gy3tEJ+/NKflRevU5OMAE8V+v/wCyX/wSr8B/A/7H4h8em2+IHjSPbIizRE6ZZOOf3UTD96wP8cg7AhFIzQB+fn7Jv/BNT4j/ALSX2PXNVjfwP4Ekw41fUIT594n/AE7QHBcEf8tG2pzkFiMV9gf8OQ/A/wD0UvxB/wCAUFfpSOOBwKWgD81f+HIfgf8A6KX4g/8AAKCj/hyH4H/6KX4g/wDAKCv0qooA/NX/AIch+B/+il+IP/AKCq2qf8EQfCjadcjTvidrMd/sPkNdafE8QfHG4KwOPoa/TOigD+Vu6t3s7maCUYkicowBzyDg1HWh4i/5GDU/+vqX/wBDNZ9ABRRRQAUUUUAFfon+x7/wSs0/9ob4G6T4/wDFHizVPDk2rzzNZWdnbRuDao3lrIxfnLMshHbbtPevhT4XfD7Uvix8RvDXg3SFzqOuahDYQtjIQyOFLt/sqCWPsDX9M3gnwjpvw/8AB+h+GdHh8jStHsobC1j/ALsUSBFz74Uc0Afnf/w5D8D/APRS/EH/AIBQUf8ADkPwP/0UvxB/4BQV+lVFAH8937d37Hjfse/EbRdHstUutd8P6zp/2uz1G6iWNzKjlZoiF4yv7tuO0i180V+7f/BVz4H/APC2f2W9Q12zt/N1rwXN/bMLKPmNsBtukz2URkSH/rgK/CSgAooooA/XDQf+CKfgnVtD06+f4ka/G91bxzlFsoMKWUNgfnV7/hyH4H/6KX4g/wDAKCv0R8F/8idoX/XhB/6LWtmgD+cz9tH9nfTv2XfjpfeA9L1e61u0t7K2uhd3kapITIm4jC8YFeFV9n/8Fc/+TzdY/wCwRYf+iq+MKACiiigD9Of2df8Agkn4R+NXwP8ABvjm98e61pt3runpeSWlvaQtHEWJ+VSeSOO9ei/8OQ/A/wD0UvxB/wCAUFfV37Bf/JnPwm/7AcX82r3ygD8Bf2/f2NdG/Y78Q+D9O0bxFf8AiFNctbi4ke+hSMxGN0UAbeud3f0rR/4J9/sQ6H+2V/wnv9s+JdQ8O/8ACOfYPK+wwRyed9o+07t27pjyBjH9417v/wAFwv8Ake/hV/2Db7/0bFW9/wAEMf8Amtn/AHBP/b+gDqv+HIfgf/opfiD/AMAoKP8AhyH4H/6KX4g/8AoK/SqigD81f+HIfgf/AKKX4g/8AoKP+HIfgf8A6KX4g/8AAKCv0qooA/NX/hyH4H/6KX4g/wDAKCj/AIch+B/+il+IP/AKCv0qooA/NX/hyH4H/wCil+IP/AKCvj3/AIKB/sSaJ+xvL4ETRvEuoeIh4iW+Mv26BI/J8j7Pjbt65885z/dFfvZX5Tf8FzP+Pn4L/wC5rP8AOxoA/LCrui6JqPiTVrTS9JsLnVNTu5BDb2dnC0s0znoqIoJYn0Ara+Gfw18RfGDx1o/g/wAKadJqmvarMILa3TgdCWZmPCoqgszHgAEnpX72fsa/sOeDf2TfCkEkcFvrnj25i/4mXiSSLL5I+aG3zzHEOnGC2Mt2CgH58/Af/gjb8QfHFpbap8R9etfANhKocaZbxi81Ag84cBhHESD/AHnI5BUV9jeDv+CQ/wCz34bhRdU03XvFkgHzPqmryRZPfi2EWBX2rRQB852P/BO39nLT49kXwq0l1xj9/NcSn83kJrK1v/gmX+zZrkbCT4awWjnpJY6newFffCzBT+INfUNFAH51fE7/AIIr/DbXLWWXwP4u17wrqHJWLURHqFp7DbiOQfXe309fzw/aV/YV+K/7LrNeeJdHTVPDJbaniLRmaezyTgCTIDRMePvqAScKWxX9ElV9Q0+11axuLG+tob2yuI2imt7iMSRyowwyspGCCDgg9aAP5X6K/Rr/AIKRf8E5ofhJDe/FL4YWLL4OLb9Y0KEE/wBlsxA86HuYCTyv/LMnI+Q/J+ctAF7QdPXV9c06xdzGl1cxwF1HKhmC5H51+uH/AA5D8D/9FL8Qf+AUFfk14L/5HLQf+v8At/8A0Ytf1H0Afmr/AMOQ/A//AEUvxB/4BQUf8OQ/A/8A0UvxB/4BQV+lVFAH5q/8OQ/A/wD0UvxB/wCAUFMn/wCCIPgxoWEPxN12OXHytJp8LKD7gMM/nX6W0UAfkb4v/wCCH/iezt5n8L/FLSdWnAJjh1bS5bJT6AvHJN+e38K+Ovjt+xX8Yf2c4HvfGXhG4i0RX2DWtPdbuy5OBukQny8noJApPpX9G9V7+wttVsbiyvbaG8s7iNopre4QPHKjDDKyngggkEHrQB/K/RX3t/wU2/YRs/2e9Xg+IfgS0aDwFrFz5F1pqZZdKu2BYBO4hkwdufusCucFBXwTQB9m/sA/sI6D+2LofjK+1nxRqPh59CubaCNLGCOQSiVZGJbd0xsHT1r6x/4ch+B/+il+IP8AwCgrO/4Id/8AIm/Fj/r/ANP/APRc9fp3QB+av/DkPwP/ANFL8Qf+AUFH/DkPwP8A9FL8Qf8AgFBX6VUUAfmr/wAOQ/A//RS/EH/gFBR/w5D8D/8ARS/EH/gFBX6VUUAfmr/w5D8D/wDRS/EH/gFBXzl+3d/wTn8Ofsj/AAf0rxjpHi/VNfubzXIdKa1vraONFR4J5C4K85BhA/E1+29fAn/Bab/k1Xw3/wBjjaf+kd7QB+KVaHh7w7qvi7XLLRtE0661fVr2UQ21jYwtNNM56KiKCSfpWeMngcmv3e/4J0/sR6V+zf8ADqw8V+INPSf4m67arNdzzpl9MhcBhaR5+6QMeYRyWyMlVFAHx38Cv+CMnjjxda2up/EzxJbeCbWQBzpGnoL2+x/ddsiKM/Qye4r668J/8EiP2efDqoNQ0zXvFBXqdV1iSPd9fs4i/SvtSigD55s/+CfH7O1jbpDH8KdEZF6GYyyt+LM5J/E1l+JP+CbP7OHie38uf4Z2dk4Hyy6beXNqy+/7uUA/8CBr6aooA/Nj4uf8EU/BesW81z8OPGeqeHL7llstcVb21Y9lDqEkjHufMPtX5x/tE/si/E79l7VI7fxvoJj06dzHa63YOZ7C5PosmBtbg/I4VsDO3Ff0h1h+NvBGg/EjwrqXhrxPpVtrehajEYbqxu03JIp/UEHBDDBUgEEEA0Afy50V9Kft4fsh3f7JHxc/s20ee98Gayj3eh383L7AQJLeQ4AMkZK5I6qyNwSQPmugD9Pv2ff+CR3hH4yfBPwX43vfH2t6dda9pkV9LawWkLJEzjJVSeSPrXoH/DkPwP8A9FL8Qf8AgFBX1t+wz/yaB8I/+xetv/Qa90oA/n+/b6/Y90f9j3xd4V0fR/EN94hi1ixlu5JL6FIzGVk2YG3qK+WK/Sn/AILef8lT+Gn/AGBrj/0eK/NagAr7c/Ye/wCCamrftR+Grzxh4o1S78IeD2zDpk8MCvPqEobDugbgRLgru7twPutWR/wT1/YTvv2pPGC+I/EsE1n8MtHnAvJhlG1OYYP2WJuw6b3H3QQBhmBH7r6RpFj4f0qz0zTLSGw06zhS3trW2jCRwxqAqoqjgKAAAB6UAfnD/wAOQ/A//RS/EH/gFBUN9/wRR+H+l2VxeXnxT1u0tLeNpprie1t0jiRQSzMxOAAASSeABX6XswRSzEKqjJJ4Ar8a/wDgpd/wUIb4sX198K/hxqOPBNrJ5er6xbP/AMheVTzFGw626kdf+WhGfugFgD4h+Mmj+CPD/wAQ9V0z4e6xqHiLwxZv5MGralEsT3jDhpERfuxk/dzyQMnGdo4qiigAooooAKKKKACiiigAoor6C/Ze/Ye+Jn7VWoRy+HtM/srwssmy58TamrJZpg/MsfGZnH91M4ONxUHNAHgdlZXGpXkFpaQS3V1O6xRQQoXeRycBVUckk8ACv0V/ZL/4JEeJPHn2LxJ8Y5bjwjoLbZY/DtuQNSuV6gTEgi3U9xzJ1BCHBr79/ZX/AGDPhn+yvZw3ek2P/CQeMCm2fxNqkatcZI+YQr92BOvC/MQcMzV9IUAcv8N/hf4T+EHhW18N+DNBsvDuiW/3LWyj2gt3d2OWdzjlmJY9ya6iiigAooooAKKKKACiiigD+WfxF/yMGp/9fUv/AKGaz60PEX/Iwan/ANfUv/oZrPoAKKKKACiiigD9E/8AgjL8D/8AhLPjF4g+JV/b7rDwrafZLF2HBvbgFSwPfZCJAR/02U1+ytfN/wDwT2+B/wDwof8AZX8IaTc2/wBn1vVov7c1QMMMJ7gBlRh6pEIoz7oa+kKAPC/2yf2lrX9lb4Px+MJYUu7ubVrKwt7Rv+WweUNOB7i3jnIPqFr2vTdStdY021v7KdLmyuokngmjOVkjYBlYH0IIP41+Ov8AwWg+M/8Awk/xk8N/Dizn3Wfhex+2XqKf+Xy5CsFYf7MKxEH/AKbNX23/AMEufjN/wtz9kvw9aXU/nav4Tkbw/dbj83lxANbnHp5LxrnuUb0oA+rtU0u01vTLzTr+BLqxvIXt54JBlZI3UqykehBI/Gv5pv2ivhDd/Af43eMfAd2HP9jag8VvJIOZbZsPBIf96Jo2/Gv6Y6/Jv/gtZ8DvseseDfizYW+IrxDoOquq8eYgaS2c+pZfOUk9o0FAH5d0UUUAf1H+C/8AkTtC/wCvCD/0WtbNY3gv/kTtC/68IP8A0WtbNAH4Tf8ABXP/AJPN1n/sE2H/AKKr4wr7P/4K5/8AJ5us/wDYJsP/AEVXxhQAUUUUAf0WfsF/8mc/Cb/sBxfzavfK8D/YL/5M5+E3/YDi/m1e+UAfkZ/wXC/5Hv4V/wDYNvv/AEbFXx/+zB+2T49/ZJ/4SX/hCIdHm/4SD7N9s/ta1ebHkeb5eza64/175znPFfYH/BcL/kfPhX/2Db7/ANGxV+ZVAH3V/wAPkvj1/wA+fg//AMFc3/x+j/h8l8ev+fPwf/4K5v8A4/XwrRQB/QN/wTt/aS8W/tSfA3VPF3jKLTYtVtten01F0uBoYvKSC3kGVZ2O7Mrc59K+oq+CP+CLv/JqWvf9jdd/+klnX3vQB8u/8FEv2kvFv7LfwN0vxb4Nj02XVbnXoNNddUgaaLynguJDhVdTuzEvOfWvzj/4fJfHr/nz8H/+Cub/AOP19j/8Fov+TUtB/wCxutP/AEkvK/E6gD7q/wCHyXx6/wCfPwf/AOCub/4/XhH7T37Y3jz9raTw2/jeHR4joAuRaf2TavDnz/K379ztn/Upjp3rwyr2g6LdeJNc07SbJPMvb+5jtYE/vSOwVR+ZFAH7D/8ABHr9mmDwV8Lbz4taxZr/AG94oLW2mNInzW+nxvgsvcGWRST6rHGR1r9E6wfAPg2w+Hfgfw/4W0tdmm6Lp8GnW4xg+XFGqKT7kLzW9QBmeJvE2leDfD+oa5ruoW+k6Pp8LXF1e3cgjihjUZLMx6Cvyv8A2hv+Cz2qNrF1pXwc8PWcWmwu0Y8Q+IInkkuAON8VuCojHcGQsSDyimk/4LOftF30mvaB8G9IvJINOit01fXEjbAuJGY/ZoW9kCmQjoS8Z6qK/LugD6Y1v/gpN+0jr1wZZvide2w3bljsbG0t1XngYSIZH1z75rrPAv8AwVi/aI8H3SPf+I9N8W2qkf6LrWlQgEd/ngET/mxr47ooA/fD9jX/AIKLeC/2rZh4eu7T/hD/AB8kZcaPcTiSK9VVy720mBuIAJMZAYDkbgCR9cV/LT4Z8S6p4N8Q6bruiX02maxptwl1aXlu22SGVGDKyn1BFf0jfsx/GaH9oH4C+DPHsaLFPq9iDdxJ92O6jYxTqP8AZEqPj2xQB6Lqul2euaXeabqNrFe6feQvb3FtOgeOaN1KujKeCCCQR6Gv50f2zv2eZP2Y/wBoTxH4Mi8x9F3Lf6PNJkmSylyYwSepQh4ye7RMa/o5r8vv+C3fw3im8M/Dfx9FFtnt7yfQrmUD76yIZ4VP+6YpyP8AfNAH5Y+C/wDkctB/6/7f/wBGLX9R9fy4eC/+Ry0H/r/t/wD0Ytf1H0AFflL+2F/wU4+L/wACv2kvGvgXw3a+GpNE0eeCO2a+0+SSYh7eKQ7mEqg/M57DjFfq1X8+H/BSn/k974o/9fVr/wCkVvQB6j/w+S+PX/Pn4P8A/BXN/wDH62fDn/Bab4x6fcD+2PDHg/WLbOSsdtcW8n0DCZgPxU1+flFAH9Df7Gv7bXhP9sHwzezadaP4e8U6XtOo+H7icStGjcLLFJhfMjJ4ztBU8EDKlvo2v5/f+CZPxAufAP7ZvgTy5mjtNaafRruNTjzUmibYp9hMsLf8BFf0BUAed/tDfCm2+OHwR8aeBrpFb+2dNlggZ+kdwBvgk/4DKsbf8Br+Z6eCS1nkhmRo5Y2KOjDBVgcEGv6pa/ml/ag8PJ4T/aS+KekRII4LPxRqUUKgYAj+0ybP/HcUAfo//wAEO/8AkTfix/1/6f8A+i56/TuvzE/4Id/8ib8WP+v/AE//ANFz1+ndAHhn7a3xz179nD9nPxL4/wDDVpp19rOmy2iQwatHJJbsJbmOJtyxujHCuSMMOcdelfmT/wAPq/jf/wBCt8P/APwXX3/yZX6E/wDBSzwfr3jz9jrxnovhrRNR8RazcT6eYdP0m0kuriQLewsxWOMFjhQScDgAmvxM/wCGTvjf/wBEb+IH/hL33/xqgD6q/wCH1fxv/wChW+H/AP4Lr7/5Mo/4fV/G/wD6Fb4f/wDguvv/AJMr5V/4ZO+N/wD0Rv4gf+Evff8Axqj/AIZO+N//AERv4gf+Evff/GqAPqr/AIfV/G//AKFb4f8A/guvv/kyvIf2nv8Agod8Rv2sPh/ZeEPF2i+F9O0201KPVI5dFtbmKYypFLGFJkuJBtxM3GM5A5658X8YfAj4l/DzRzq3ir4eeK/DOlCRYjfaxolzaQb2ztXfIgXJwcDPOK4agD3H9h/4f23xQ/a0+GHh+9iWeyk1dLueFxlZI7dWuWQjuGEJB9jX9G9fz1f8E4dai0H9tn4WXMzrGkl9PagscDdNaTQqPqTIAPc1/QrQBV1TU7XRdMu9RvpltrK0he4nmf7scaKWZj7AAmvxs/aE/wCCxHxH8Wa5qFh8Lbe08F+G0kaO21C4tkudRnQHG9vM3Rx7hztCErn75r9kdY0m08QaRfaXfwi4sb2CS2uISSA8bqVZePUEivxh+O//AAR5+Kng/Xb24+G0ll468OvIzW1u93HaahCmchZFlKxsQMDcr5bGdq9KAPnvUP28/wBoPU5hJN8WvEiMDnFvciFfyQAV1ngP/gpt+0R4H1W3un8dyeIrWNgZNP1y0iuIphnozBRIPqrg+9eYeLP2TfjR4HuJIdZ+Fni21EfWaPSJ5oPwljVkP4NXmuq6HqWhT+TqWn3Wnzf887qFom/JgKAP6EP2Lv2zvDn7YHge6vbO1/sPxVpJSPVtEeTf5ZYHZLE2BvibDYyAQQQexb6Lr+Zj4KfH7x9+zr4mvNf+HviBvD2rXdo1jPMLWC5Dwl0cqUmR1+8inOMjBwcE59p/4ejftO/9FM/8oGl//I1AH6ff8FVPhTa/Ej9kPxFqfkB9V8KzQ6zZyBfmChxHOuf7vlSOxHcovpX4L19I+Mv+CjH7Q3xA8J6x4Z1/4gDUND1e0ksb21OiacnmwyKVddyW4ZcgnlSCOoINfN1AH9Gn7DP/ACZ/8I/+xetv/Qa90rwr9hf/AJM/+En/AGL9t/KvdaAPyA/4Lef8lT+Gn/YGuP8A0eK+Zf2JP2Nde/a4+Iy2g87TPBOlusmt60q/cU8iCLIwZnxx2UZY5wA335/wUW/Zi8U/tVftRfCrwp4ejNtZR6NPPqusSRlodPtvtABdvVjyETOWPoAxH3J8Fvgz4W+AXw50rwV4QsBZaRYJyzYMtzKfvzSsAN0jHkn6AAAAAA2/AvgbQvhn4P0nwv4Z02HSNB0uBbe0s4BhY0H6liSSWOSSSSSSTW9RX5rf8FNP+Chf/CBW+pfCP4aal/xU0ymDXtctX505CMNbRMP+W5HDMP8AVg4Hzk7ADif+CnP/AAUM/tBtV+Dfwy1L/RQWtvEmvWkn+tPR7KFh/D1EjDryg43Z/LaiigAooooAKKKKACiiigArofAXw98S/FLxRZ+HPCWiXviDW7s4isrGIyOR3Y9lUd2OABySBXPV/S38CP2b/h9+zd4XGieBNAh0xHA+1X0n7y8vGH8U0x+ZuckLwq5O0AcUAfD37JX/AASB0fwv9i8TfGuaHX9WXEsfhWzkJsoD1H2iQYMzDui4TIIJkBr9JNL0uy0PTrbT9OtILCwto1igtbWJY4okAwFVVACgDoBVqigAooooAKK87+Nn7QHgL9njwq+v+PPENtotoQwt7djvubtwPuQxD5nbp0GBnJIHNfkB+1p/wVS8efHL7Z4e8CC5+H/gqTdG5glxqV8h4/eyqf3akf8ALOM9yC7g0Aff/wC1p/wUw+HX7N/2zQdFePx148jzGdLsJh9ms36f6TOMhSD1jXL8YOzOa+Gv+H1fxv7eFfh/j/sH33/yZXwBRQB9/wD/AA+r+N//AEK3w/8A/Bdff/JlH/D6v43/APQrfD//AMF19/8AJlfAFerfs/8A7L/xG/aY8Rf2V4F0CW+ijcLd6rcZisbMHvLMRgHHO0ZcgcKaAPqn/h9X8b/+hW+H/wD4Lr7/AOTK/SX9iH43fEr4/fB9/FPxM8GQeD9RlvGWwFrBLbxXtpsQrMsUru6gsWAJOGABHFeZ/sn/APBMD4c/s+fY9e8TJF4/8cR4cXl9CPsVm/X9xAcgsD0kfLZAKhOlfaFAH8s/iL/kYNT/AOvqX/0M1n1oeIv+Rg1P/r6l/wDQzWfQAUUUUAFe6/sQ/BE/tAftNeC/C09v5+jpdf2jqoIyv2OD95IrezkLH9ZBXhVfr1/wRZ+CH9ieA/FvxUv7fbda5P8A2PprsORawkNMyn+68pVfrb0AfpdWf4g16x8LaDqWtanOtrpunW0t5dTt0jijQu7H2Cgn8K0K+cf+CgOi/ELxd+zP4g8KfDTw/c+IPEHiGSLTZo7WWONoLRiXncmRlBDKnlYzn9704yAD8FvjJ8Sr74xfFbxZ421HcLrXdSmvvLY58pGclIx7Im1R7KK+0f8AgjZ8Zv8AhC/j7rPgK8n2af4wsC1ujHj7ZbBpEx6ZiNx9SFFeJf8ADt39pL/oluof+Btp/wDHq6j4WfsO/tQ/Cn4k+GPGWl/C7UPt+hajBqES/b7QB/LcMUP77owBU+xNAH7115B+1v8ABSP9oT9nfxp4JEavqF5ZNNprNxtvIiJIOewLoqk/3Wb1r1q2mNxbxSmJ4TIgYxyABkyM4OCRkfWpaAP5WpoZLeZ4pY2iljYq8bghlYHBBB6GmV9Wf8FM/gf/AMKV/at8RtaW/k6H4o/4qCx2jCgzM3noMcDEyy4UdFZK+U6AP6j/AAX/AMidoX/XhB/6LWtmsbwX/wAidoX/AF4Qf+i1rZoA/Cb/AIK5/wDJ5us/9gmw/wDRVfGFfZ//AAVz/wCTzdY/7BFh/wCiq+MKACiiigD+iz9gv/kzn4Tf9gOL+bV75Xgf7Bf/ACZz8Jv+wHF/Nq98oA/Iz/guF/yPnwr/AOwbff8Ao2KvzKr9Nf8AguF/yPnwr/7Bt9/6Nir8yqACiiigD9sf+CLv/JqWvf8AY3Xf/pJZ19718Ef8EXf+TUte/wCxuu//AEks6+96APgj/gtF/wAmpaD/ANjdaf8ApJeV+J1ftj/wWi/5NS0H/sbrT/0kvK/E6gAr1X9k+zi1D9qL4Q286h4ZPF2kh1PRh9siyPxryqvQP2edej8K/H74aa1MQsOneJtMu5CTgbY7qNzn8BQB/TRRRRQB/PL/AMFFtbm179tP4pTzSNIYdQjtF3fwrFbxRgD2GyvnGvqX/gpv4PuPCH7anxA81MQao9tqdu2Mb0lt49x/CQSL/wABr5aoAKKKKACv22/4Iy69Lqn7KOrWUsjONM8UXdvEp/hjaC2lwPbdI5/E1+JNfuV/wR98H3Hhn9j+LUZ02r4g1691OHPUoojtv/QrZqAPt6vin/gr1o6an+xvqFyy5bTtasLpD6Eu0WfylP519rV8Qf8ABYTxBHo/7H8lm7APquv2NogzySokmP6QmgD8T/Bf/I5aD/1/2/8A6MWv6j6/lw8F/wDI5aD/ANf9v/6MWv6j6ACv58P+ClP/ACe98Uf+vq1/9Irev6D6/nw/4KU/8nvfFH/r6tf/AEit6APmaiiigD1v9kO8Nj+1X8HpQcf8VdpSH6Ndxqf0Nf0m1/N/+xZosmvftbfCC2iUs0fiewuiB/dhmWZj+UZr+kCgAr+dT9vm0Fl+2R8WY1GA2tySf99qrH/0Kv6K6/nP/bwvl1D9sT4tSryF16aH8Uwh/VaAPvX/AIId/wDIm/Fj/r/0/wD9Fz1+ndfmJ/wQ7/5E34sf9f8Ap/8A6Lnr9O6ACiud8f8AxC8OfCzwpeeJvFmr2+haDZlBcX90SI4y7qiZwD1ZlH415D/w35+zz/0Vjw//AN/X/wDiaAPoCivn/wD4b8/Z5/6Kx4f/AO/r/wDxNH/Dfn7PP/RWPD//AH9f/wCJoA8h/wCCwn/Jnsv/AGH7H+UlfhrX66f8FO/2qvhL8YP2YZPD/gzx3pPiLWTrNpcCzs3Yv5aiTc3IHAyPzr8i6ANbwj4o1HwP4r0XxHpE32fVdIvYdQtJsZ2TROHRvwZRX9Hv7NP7RXhj9pz4V6Z4w8N3UbSSIsepaduzLp91tBkhcdeD91ujLgjrX81ld78GPjt45/Z98XJ4k8B+ILjQtRwEmWPDw3Mec+XNE2VkX2YcHkYIBoA/pror8sPhL/wW3t/stta/Ev4ezC4UYm1TwvcKwf3FtMRt/wC/p/Cvofw3/wAFaf2c9dVTeeI9W8PM38OpaNOxH18hZB+tAH2RUV1awX0LQ3EMdxC33o5VDKfqDXg+g/t8fs9eJNv2T4s+HYd3T7fO1n+fnKmK9H0D44fDnxWUGieP/C+sFvu/2frNtPn6bHNAFHxP+zn8KvGkbprvw28J6ru/jutFt3cH1DFNwPuDXyh8ev8AgkF8KPiJa3V74Bmuvh1rzZaOOF2utOkb0aFzuTPHKOAv909K+8s55HIpaAP5mPjp8CfGP7OvxAvfB/jXTDYalB+8hmQloLuEkhZoXx86Ng+4IIIBBA8+r98v+Cmn7PNh8b/2Z9f1WO0jbxP4Pt5Na0662/vPKjXdcw5HJDxKx293RPSvwNoA/oz/AGF/+TP/AISf9i/bfyr3WvCv2Fv+TP8A4Sf9i/b/AMq91oATaNxbA3EYJxzx/wDrP50tJnt3paAPgv8A4KTft/L+z/pM/wAOfAl2G+I2o24N1fR8jRbd1yH/AOu7qcoP4Qd5/hDfifcXEt5cSzzyvNPKxeSSRizOxOSST1JPev3z/b1/YY0j9rLwb/aWkrb6V8SNJhI03UmG1LtBk/ZZz3Qkna3VGOehYH8HfFXhXV/A/iTUvD+v6dcaTrWmztbXdldJtkhkU4Kkf16EcjigDKooooAKKKKACiiigAooooAK/qor+Vev6qKACiivn/8Aag/bc+Gf7K2muniPU/7T8TvHvtvDWmMsl5JkfKzjOIUP958ZGdoYjFAHvV5eQafaT3V1PHbWsCNLLNM4RI0UZZmY8AAAkk9MV+dP7Wn/AAV28N+A/tvhr4ORW/i7Xl3RSeIrgE6bbHoTCAQbhh2PEfQ5cZFfAn7VH7e3xM/aou5rPVb3/hHvB2/dB4Z0uRhBgHKmd+GnYcct8oIyqrXzdQB1HxI+KHiv4veKrrxJ4z1698Ra3c/fu72TcQvZEUfKiDPCqAo7AVy9FFABWl4b8M6v4x1yz0XQdMu9Z1e8kEVtY2MLTTTOf4VRQST9Kza/oY/Yf/ZX8H/s7fBzw3Ppuk2r+L9V0yC51jXHQNcTSyIrtGrnlYlJ2hBgfKCQWJNAHxf+yf8A8Eebi8+x+JPjhdNaw8SR+EdNn/eN7XU6n5fdIjnn74ORX6jeD/Beg/D3w7Z6B4Z0ey0LRbNNkFjYQrFEg9lA6nqT1J5PNbVFABRRRQB/LP4i/wCRg1P/AK+pf/QzWfWh4i/5GDU/+vqX/wBDNZ9ABRRRQBf8P6DfeKde03RdLt2u9S1G5js7W3T70ksjhEUe5YgfjX9MHwP+Ftj8E/hD4S8C6dta30PTorRpVGBNKBmWXHq8hdz7sa/Gz/gkj8EP+FoftNx+KL2383RvBNt/aTlhlTdvmO2U+4PmSD3hr9zKACisHx5420j4a+C9c8V6/c/ZNF0azlvruYDcVjjUs2B3Y4wAOSSB3r5I/wCHvH7PP/QS8Qf+Cd/8aAPtWivir/h7x+zz/wBBLxB/4J3/AMaP+HvH7PP/AEEvEH/gnf8AxoA+1aK+WPhP/wAFKvgj8ZviFovgvw/qmqrrWrytDaC+05oYmkCMwUuTwTtwPUkDvX1PQB8F/wDBYL4Hf8LC/Z5s/HFjb+Zq3gq786VlXLNYzlY5h77XEL+yq9fiXX9SHjDwrpvjrwnrPhvWIPtOk6vZzWF3D/fhlQo4/JjX8zfxZ+HOo/CH4meJ/BerD/T9C1CaxkfbgSBGIWQD+6y4YezCgD+lH4S6xF4i+Ffg3VbdxJBfaLZXUbr0ZXgRgfyNdXXxt/wSr+O9n8Wv2XdI8PS3IbxF4L/4lF5AzZf7OCTayAdkMf7se8Le1fZNAH46/wDBaT4Pano/xb8MfEmG3eTQdY01NKnnVcrFeQs7BWPbfEy7c9fLf0r84a/qC+I/w28M/FzwbqPhTxfo9vrugaggS4s7kHBwQVYMCGVgQCGUggjIIr88fiV/wRH8NapqU914F+I1/oFox3Lp+s2C3wXPYTI8ZCjtlWPqT1oA/IurOl6Xd63qdpp2n20l5f3kyW9vbwqWeWR2CqigdSSQAPev0z0r/gh3r8l0BqXxY022ts8ta6NJM+Po0yDP419ffsu/8E3fhb+zJq1t4igW68XeMoB+61nWNu22YjBMEKjbGSP4mLsOcMASKAPb/gB8PZfhP8D/AAH4OuSGu9E0W0srllIIMyRKJSCO2/diu/opskixRs7sERRlmY4AHqaAPx8/4Lda1DP8YPhzpKuDPa6FNdOncLLcMqn8TA35V+blfQf7enx0tv2hP2n/ABb4l0y4+06BbOmlaVKpyr20A2iRT/dkfzJB7SCvnygAooooA/bH/gi7/wAmpa9/2N13/wCklnX3vXwR/wAEXf8Ak1LXv+xuu/8A0ks6+96APgj/AILRf8mpaD/2N1p/6SXlfidX7Y/8Fov+TUtB/wCxutP/AEkvK/E6gApVZkYMpKspyCOCKSigD+l/9m/4rW/xw+BPgjxvBKsr6vpkMt1sOQl0o2XCf8BlWRfwr0mvyI/4I+/tYWnhPWr74L+Jr0W9lrNyb3w9PMwCJdkAS22T08wKrIOm5WH3nFfrvQB+fn/BWT9kLU/jR4L034k+ELBtQ8T+F7d4L+wt4y017YFt+UA5ZoWLsFHJWR8cgA/i1X9VFfIf7Rn/AATC+D/x+1S712C2uvA/ii6dpZ9R0LaIrmQ8lprdgUJJJJKbGJOSxoA/BOiv051D/gh74jjumFj8VtLnt9/D3GjyRPtz12iVhnHbP412vgX/AIIg+HbO6SXxj8TtS1a3yC1roumx2R+nmSPLn/vgUAfm3+z18AfFP7SfxO0vwX4VtWe4uXDXd8yEwWFuD888pHRVHQdWJCjkgV/Rx8M/h/pXwp+H3h3wdocXlaToljFY24I+ZlRQN7erMcsT3JJrC+Cf7P8A4C/Z38LtoPgHw7b6FZSMr3EilpJ7pwMB5ZWJZzycZOBk4AHFeh0AFfkp/wAFtPi3DqHibwD8NrSZXfToJdb1BFOdry/uoFPoQqTHHXEinvz+nPxg+LHh74H/AA313xt4ouha6PpNuZpMEb5X6JEgPV3Yqqj1YdBzX84Hxs+LmtfHb4q+JPHfiBh/aWtXRnMSsSsEYAWKFSf4URUQeyigDB8F/wDI5aD/ANf9v/6MWv6j6/lw8F/8jloP/X/b/wDoxa/qPoAK/nw/4KU/8nvfFH/r6tf/AEit6/oPr4p+PH/BK34ffH/4teIfH+seLfEunalrUkck1rYm38lCkSRDbuiJ6IDyepNAH4W0V+yn/Dkv4V/9D14w/wC+rX/4zXQeD/8AgjR8ENA1CK61fVfFfiZI33Gzu76KCBx6N5USv+TigD5U/wCCO/7PmoeMPjXc/FK9tHTw74VglgtLh1+WfUJozHsXPXZE7sfQtH61+z9Yvg3wXoPw78M2Hh7wzpFnoWiWKeXbWNjEI4oxnJwB3JJJJ5JJJJJraoAK/mN+OPixPHvxq8feJYn8yHWNfv8AUI2znKS3DuuPbDCv32/bm+Odt+z/APszeMfEBulg1i8tW0rSE3YeS8nUohX1KLvlPtEa/nToA/W3/gh3/wAib8WP+v8A0/8A9Fz1+ndfmJ/wQ7/5E34sf9f+n/8Aouev07oA+TP+CqP/ACY38QP+uum/+nC3r8Cq/pZ/aU+BVh+0n8G9c+HupapcaNZ6q1uz3lqivInlTxzDAbjkxgfjXxJ/w5D8D/8ARS/EH/gFBQB+QNFfr9/w5D8D/wDRS/EH/gFBR/w5D8D/APRS/EH/AIBQUAfkDRX6/f8ADkPwP/0UvxB/4BQV85ft3f8ABOfw5+yP8H9K8Y6R4v1TX7m81yHSmtb62jjRUeCeQuCvOQYQPxNAHhX7FX7NGn/tX/GKbwPqHiOXwwo0ue/iu4bVbhneN4x5e0uvVXY5z/D0r7t/4cc6H/0VvUP/AARx/wDx+vgb9if4xQfAn9qDwH4svphBpMd79j1GRjhUtrhWhkdvZBJv/wCAV/RurB1DKQykZBHINAH5OfEz/gi3F4R+HfiXXNB+It/r+s6bp095aaUdHSP7ZJHGXWEMJjgtjaOOpFfl3X9VFfEH7SH/AASe+GPxw8QX3iTw7qN38PPEV87TXJsIFuLGaRiS0jW5KlWJ67HUHk4yc0AfhtRX6Qap/wAER/iJDdMunfEPwxdW3aS6guYHP/AVVx/49Uuh/wDBETx7cXgXWPiP4csLTvLY2txcv/3wwjH/AI9QB5x/wTF/am8feBfj54S+HY1W91nwT4guDYSaLcSNLHaMVYrPADny9pGWC/KV3ZGQCP3Kr5U/ZH/4J2fD39lHUf8AhIbe5ufFvjYxNCNc1CNY1t0YYYW8KkiPcOCxZmwSAwBIP1XQBR13S4db0PUNOuQpt7y3kt5QwyNrqVOfbBr+WWv6S/2tvi5afA/9nPx54uuJ1huLbTJYLFScGS7lHlQKO5/eOpOOgDHtX82lAH9GX7Cn/Jnvwk/7AFv/ACNe7V4T+wp/yZ78JP8AsAW/8jXu1AH51f8ABQz9qjxR+yf+1F8LvEuhO15pVxos0OsaLJIVhv7cXHQ/3ZFySj4ypJ6qWU/cHwc+MPhf48fDzSvGfg/UF1DRtQTIzgSwSD78Mq5+WRTwR+IyCCfy0/4Lef8AJVvhr/2Bbj/0fXzR+xH+2Zr37I3xDFyPO1TwRqjqmtaKrfeUcCeHPAmQdOgYfKccFQD+hevjD/goV+wPYftPeG5PFfhS3gsPihpkGIZMiNNWhUcW8p6Bx/BIen3W+Ugp9YeAvHmg/E7wfpPinwxqUOr6DqkAuLW8gOVdT2I6qwIIKnBUgggEGt+gD+WPWNHvvD2rXml6pZz6fqVnM1vc2lzGY5YZFJDIynkEEEEGqdftt/wUd/4J8w/tAaTc/ELwDZRwfEixhzdWcYCrrcKjhT2E6gYVj94AIf4Sv4nXlpPp91Na3UMltcwO0UsMyFHjdThlZTyCCCCDQBFRRRQAUUUUAFFFFABX9RPjrx94c+GXhm88ReK9astA0S0XdNe30ojjX0Az1Y9AoySeACa/l2r1D49ftLfEP9pTxL/bHjvxBNqXlk/ZdPi/dWdmD2ihHyrxgFjljgbiaAPuL9rX/gr9qviT7b4Z+CcMuh6WcxS+K72IC8mHQm3iPEKns75fB4EZFfmvqurX2u6lc6jqV5cahqF1I0s93dStLLK5OSzuxJYk9STVWigAooooAKKKKACv6hfhv/yTzwv/ANgq1/8ARK1/L1X29o//AAV++Omh6RY6bbWfhE29nBHbxmTTJS21FCjJ8/rgUAfuVRX4g/8AD5L49f8APn4P/wDBXN/8fo/4fJfHr/nz8H/+Cub/AOP0Aft9RX4g/wDD5L49f8+fg/8A8Fc3/wAfo/4fJfHr/nz8H/8Agrm/+P0AfEviL/kYNT/6+pf/AEM1n1LeXT3t3NcSY8yZ2kbb0yTk1FQAUUUqnawJAYZ6HvQB+8P/AASr+B//AAqP9lfStXvLfydb8ZSnW7gsMMLdgFtUz/d8oCQe8zV9jV+HGm/8FgPjjo+nWthZaZ4MtbK1iSCCCPSpQscagKqgef0AAH4VZ/4fJfHr/nz8H/8Agrm/+P0AfXv/AAWQ+NX/AAhPwD0jwFZz7NR8Y3wNwqnn7FbFZH+m6UwD3AcetfixXrH7SP7TfjT9qjxpZeJvGz2QvbOyWwt4NNhaGCOMO75Clm+Ys5yc84HoK8noAKKKKANjwb4r1HwJ4u0TxJpEvkaro97Df2kv92WJw6H81Ff01/DTx5p3xS+HvhvxhpJzpuuafBqEAJyVWRA+0/7S52n0INfy+V9W/A7/AIKXfGH4AfDPSvAvh0aBeaJphl+ytqllJNMiySNIV3CVcqGdsccA4oA/fuvx0/4LP/A//hGfip4b+J9hb7bLxNbf2fqDqOBeW6gIzH1eEqB/1wauM/4fJfHr/nz8H/8Agrm/+P15p+0J/wAFD/ib+0z8O5PBnjPTvDLaWbqK8jlsbCSOeGaPOGRjKwBKs6ng8OaAPNf2av2kPFn7LvxNs/GHhWZXIHkX+mzE+Rf2xILRSY6dAQw5UgH1B/ev9mf9rb4fftT+FY9S8JaokerRRhtQ8P3bqt7ZNxncn8SZ6SLlT6g5A/m/rR8O+JNX8Ia1a6voWqXmjaratvgvtPneCaJvVXUgg/Q0Af1L0V+Gfwr/AOCu/wAc/ANrDZ65Jo/jyzjG3zNYtTHdbewEsJTJ93VjX0L4b/4LiadJAq+IPhNdQTD70mm60sqt7hXhXH03H60AfqPRX5o3H/Bb7wasLGD4Y65JL2WTUIUU/iFP8q8v8bf8FuvGuoRyp4S+G+h6IW4SXVr2a/Ye+EEIz+Y+tAH67ahqFrpNjcXt9cw2dnbo0s1xcSCOONAMlmY8AAdSa/J7/god/wAFNrTxZpOp/DD4P6iZ9LuVa21rxTASFuIzkPb2p7oRkNL/ABDIX5TuPxH8cf2vvi3+0UzReNvGN5faXu3Lo9ri2sVwcj9zGArEdmfc3vXjlABRRRQAUUUUAftj/wAEXf8Ak1LXv+xuu/8A0ks6+96/ns/Zv/4KAfE79lvwHdeEvBtvoMulXOoSak7apZSTS+a8ccZwyyKNuIl4x616r/w+S+PX/Pn4P/8ABXN/8foA+x/+C0X/ACaloP8A2N1p/wCkl5X4nV9K/tIf8FAPid+1J4DtfCXjK30GLSrbUI9SRtLspIZfNSOSMZZpGG3ErcY9K+aqACiiigCS1uprG5iuLeWS3uIXEkcsTFXRgchgRyCDzkV+v/7DP/BVLSPGdjp/gf4zahBoviSNVgtPFVwRHaX+BgC5bpDL/tnCN32nAb8fKKAP6pLe4iuoI54JEmhkUOkkbBlZSMggjqCO9SV/OD8EP2zPjD+zysdv4N8aXtvpCnP9jX2Lux9wsUgITPcptPvX2J4J/wCC3njGxWNPFvw10XWegeTR76WxP12yCbn2yPwoA/XqivzUj/4Le+CjGpf4Z6+r4+YLfwEA+xwM1k+I/wDguHo0VrjQPhRfXVwR97UtYSFF98JE5b6ZFAH6g1538bP2gPAX7PPhSXX/AB14htdHtgrGC1Zg11eMB9yCIfNI3ToMDOSQMmvyB+J3/BYP44eNrWS08PRaH4Ft3BHnabaG4usHgjzJy6jjuqKR618Z+MPGviD4ga9PrXifW9Q8QavP/rL7Url55m9BuYk4GeB0FAH0F+2x+3N4m/a88TRQGF9B8CaZMz6ZoavlmbGPPuCOHlIyAB8qAkLnLM3zHRRQBs+C/wDkctB/6/7f/wBGLX9R9fyv6bfy6VqNrew7TNbSpMm4ZG5SCM+2RX3F/wAPkvj1/wA+fg//AMFc3/x+gD9vqK/EH/h8l8ev+fPwf/4K5v8A4/R/w+S+PX/Pn4P/APBXN/8AH6AP2+or8Qf+HyXx6/58/B//AIK5v/j9UNQ/4LA/tBXgPk3Hhqw/699Iz/6G7UAfubXnnxq/aA8Bfs9+FpNe8deIrXRbbaxgt2bdc3bAfchiHzSN9BgZySBzX4XeN/8Ago7+0V48jeG7+JeoaXbsMCPQ4YdPK/SSFFf/AMer5717xFqvirVJtS1rU7zWNRmOZby/uHnmf/edySfxNAHvn7bH7ZWu/te/ESO/khk0jwfpW+LRdFZ8mNSfmmlxwZXwM44UAKM4LN850UUAfrb/AMEO/wDkTfix/wBf+n/+i56/Tuv51P2Y/wBtj4hfsm6dr1l4Jg0WWHWpYZrr+1bR5iGjDBdu2RcDDnPWvbf+HyXx6/58/B//AIK5v/j9AH7fUV+IP/D5L49f8+fg/wD8Fc3/AMfo/wCHyXx6/wCfPwf/AOCub/4/QB+31FfiD/w+S+PX/Pn4P/8ABXN/8fo/4fJfHr/nz8H/APgrm/8Aj9AH7fV8Cf8ABab/AJNV8N/9jjaf+kd7Xx5/w+S+PX/Pn4P/APBXN/8AH68o/aS/b++Jv7U3gWz8JeM7fQYtLtdRj1ONtLspIZfOSOWMZZpGG3bM/GOuKAPmyv1v/wCCcX/BSLQ7rwrpPws+K+sJper2CraaL4hvn2wXUAGEgnkJwkijCq7YVlABIYfP+SFFAH9U6sHUMpDKRkEdDS1/Oh8D/wBuT40fs+wW9j4W8Z3Uuhw4VdE1ZReWaqP4USTJiH/XMpX1l4V/4LfeNbNU/wCEk+Geg6s38R0q/nsQfpvE2P1oA/X2ivzOsv8AguB4Qkt1a7+F+twT/wASQ6lDIo+jFFJ/Kqut/wDBcLw9DbZ0j4U6neXH92+1iOBB+KxOT+VAH6d1zPxE+JnhX4S+GLnxF4x1+x8OaLbj57u/mCKTjhVHV2PZVBY9ga/H74hf8Fnvi94ijeDwt4e8O+EImHE5ie+uV+jSER/nGa+L/ij8ZPG/xq8QtrfjnxPqPibUjnZJfTFkhB6rFGMJGv8AsoAPagD6F/b8/bo1D9rTxdDpWjJPpnw40aZn06ym+WW8mwVN1MB0bBIVf4VY92avkmiigD+jL9hT/kz34Sf9gC3/AJGvdq/Bj4W/8FTPjL8Ivh5oHgzQ7Xwu+kaJaJZ2rXenSvKY16bmEwBP4Cup/wCHyXx6/wCfPwf/AOCub/4/QB33/Bbz/kq3w1/7Atx/6Pr8169m/aZ/aw8a/tX69o2r+NYtKiutJtntbcaVbNCpRm3HcGdsnNeM0AfXv/BP79uzUf2VPGA0PxBLcX/wy1ecG+tFy7afKcD7VCv0A3oPvKO7KK/dzQde07xRotjrGkXsGpaXfQpcWt5ayB4po2AKurDgggg1/LNX0v8As7/8FCvi7+zP4Ll8KeGLzTdR0HzjPb2mt2z3AtGbJcQlXUqrH5ivIzkgAlsgH9CNfnR/wUq/4J4r8VLS/wDip8NNNC+NLdDLrGi2yY/taNRzNGo/5eAByP8AloB/fHz/ACx/w+S+PX/Pn4P/APBXN/8AH6P+HyXx6/58/B//AIK5v/j9AHws6NGzKylWU4KsMEH0pK7T4xfFO9+NHxA1Pxhqej6Pouqak3m3cWh27W8E0v8AFKUZ2w7dWIwCecZJJ4ugAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooA//2Q=="
                                alt="Autodesk"
                                width="140"
                                height="30"
                                border="0"
                                padding-left="5"
                                style="display:block;width:140px;height:30px !important;border:0;outline:none;padding-left:5px;text-decoration:none; -ms-interpolation-mode:bicubic;"
                              />
                            </td>

                            </tr>
                              <tr>
                                  <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                                  <!-- Logo -->
                                  <img class="ImgAutodesk" id="logoImg" src="{{IMAGE_SRC}}" alt="Autodesk" width="600" height="280"
                                  style="display:block;width:600px;height:280px;border:0;outline:none;text-decoration:none;-ms-interpolation-mode:bicubic;" />
                                </td>

                                </tr>
                                  <tr>
                                    <td align="right" valign="middle" style="padding:5px 12px 8px 12px; color:#ffffff; font-size:14px; font-weight:bold; text-align:right;">
                                      GET - Business Systems Engineering
                                    </td>
                                  </tr>
                                </tbody>
                                </table>
                              </td>
                            </tr>

                             <tr>
                              <td>
                                <div class="EditContent" style="font-family: Calibri, Arial, Helvetica, sans-serif; font-size:11px;">

                                  <!-- EMAIL BODY (can remove tag, content remains) -->
                                  <div class="email-body">

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p>Hi All,</p></span>
                                    </div>

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p class="editable-placeholder" contenteditable="true" data-placeholder="Compose your email content here" 
                                        style="margin:0;
                                        font-family:Calibri,Arial,Helvetica,sans-serif;
                                        font-size:11px;
                                        color:#000000;">&nbsp; &nbsp; &nbsp; &nbsp; &nbsp; &nbsp; {Compose your email content here}</p></span>
                                    </div>

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p>Thanks & Regards,<br>{Your Name}</p></span>
                                    </div>
                                  </div>

                                </div>
                              </td>
                            </tr>
                            <tr>
                              <td style="padding:8px 8px 8px 8px; background:#d1d1e0;">
                                <div style="font-size:14px;font-family:Calibri,Arial,Helvetica,sans-serif;font-weight:bold;margin:6px 0 6px 0; padding:0;">
                                  What's New
                                </div>
                                <ul style="margin:0; padding:0 0 0 18px; mso-padding-alt:0 0 0 18px;">
                                  <li style="margin:0; padding:0; mso-margin-top-alt:0; mso-margin-bottom-alt:0; line-height:16px;">
                                    {Latest updates}
                                  </li>
                                </ul>
                              </td>
                            </tr>
                            
                            <tr>
                              <td bgcolor="#000000" style="padding: 20px; text-align: center; border-bottom: 6px solid #FFFF00; font-family: Arial, sans-serif; font-size: 12px; color: #ffffff;">
                                  © Autodesk | <a href="https://share.autodesk.com/sites/LegalTopicsToolkits/Shared%20Documents/Global%20Privacy%20Policy/Autodesk%20Global%20Privacy%20Policy_final.pdf" style="color: #ffffff; text-decoration: underline;">Privacy Policy</a><br>
                                  Contact: <span style="color: #FFFF00; font-weight: bold;">Team Pyramid - ESAE.Finance.Team.Pyramid@autodesk.com</span>
                              </td>
                          </tr>

                          </tbody>
                        </table>
                         
                        </td>
                        </tr>
                        </tbody>
                        </table>
                        <!--[endif]---->                 
                  </div>

            <!--[if mso]>
                </td>
              </tr>
            </table>
            <![endif]-->
          </center>


          </div>
              
          <!-- END: Body wrapper DIV -->
        </body>

              </html>
              ` ,

        template3: `
        <!DOCTYPE html>
              <html lang="en" dir="auto" xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
              <head>
              <!--[if !mso]><!-->
              <meta http-equiv="X-UA-Compatible" content="IE=edge">
              <!--<![endif]-->
              <meta name="viewport" content="width=device-width, initial-scale=1">
                <title>Autodesk Quarterly News</title>
                <style>
                #outlook a { padding:0; }
                  body { font-family: Calibri, Arial, Helvetica, sans-serif; margin: 0; padding: 0; background: #fff; color: #000; }
                  img {display:block;border:0;max-width:100%; height:auto;line-height:100%; outline:none;text-decoration:none;-ms-interpolation-mode:bicubic; width="600"; height="399";}
                  .container { max-width: 600px; margin: auto; border: 1px solid #ccc; }
                  .header { background: #000; display: flex; height: 180px; border-top: 6px solid #FFFF00; padding: 10px; gap: 10px; color: #fff; }
                  .header-left { width: 45%; display: flex; flex-direction: column; justify-content: center; }
                  .header-right { width: 55%; }
                  .header-right img { width: 100%; height: 100%; object-fit: cover; }
                  .title-strip { background: #FFFF00; color: #000; font-size: 13px; font-weight: bold; padding: 4px; display: inline-block; }
                  .subtitle, .team { font-size: 12px; font-weight: bold; }
                  .hello-message { font-size: 16px; font-weight: bold; text-align: left; padding: 15px 20px; }
                  .section-title { background: #000; color: #fff; font-size: 14px; font-weight: bold; padding: 6px 12px; border-top: 6px solid #FFFF00; }
                  .label { font-weight: bold; }
                  table { width: 100%; border-collapse: collapse; margin: 0 0; }
                  th, td {padding: 10px; text-align: left; font-size: 12px; }
                  th { background: #000; color: #fff; border-top: 4px solid #FFFF00; }
                  .footer { background: #000; color: #fff; text-align: center; padding: 30px; font-size: 12px; border-top: 4px solid #FFFF00; }
                  .footer a { color: #FFFF00; }
                </style>
              <!--[if mso]>
            <noscript>
            <xml>
            <o:OfficeDocumentSettings>
              <o:AllowPNG/>
              <o:PixelsPerInch>96</o:PixelsPerInch>
            </o:OfficeDocumentSettings>
            </xml>
            </noscript>
            <![endif]-->
            <!--[if lte mso 11]>
            <style type="text/css">
              .mj-outlook-group-fix { width:100% !important; }
            </style>
            <![endif]-->
            
            
            <style type="text/css">
              @media only screen and (min-width:480px) {
                .mj-column-px-600 { width:600px !important; max-width: 600px; }
                .mj-column-px-300 { width:300px !important; max-width: 300px; }
              }
            </style>
            <style media="screen and (min-width:480px)">
              .moz-text-html .mj-column-px-600 { width:600px !important; max-width: 600px; }
              .moz-text-html .mj-column-px-300 { width:300px !important; max-width: 300px; }
            </style>
            
            <style type="text/css">

            @media only screen and (max-width:479px) {
              table.mj-full-width-mobile { width: 100% !important; }
              td.mj-full-width-mobile { width: auto !important; }
            }
          
            </style>
                <style type="text/css">
              p,
              h1,
              h2,
              h3 {
                font-size: inherit;
                margin: inherit;
              }
                

              .hide-on-mobile {
                display: table !important;
              }

              .show-on-mobile {
                display: none !important;
              }

              @media only screen and (max-width: 480px) {
                .hide-on-mobile {
                  display: none !important;
                }
              
                .show-on-mobile {
                  display: table !important;
                  width: 100% !important;
                }
              }

              @media only screen and (max-width: 480px) {
                .table-element {
                  overflow-x: auto;
                  max-width: 480px;
                }

                .mj-outlook-group-fix {
                  max-width: unset;
                  overflow-x: unset;
                }

                .table-element table {
                  width: 600px;
                  font-size: 14px;
                }

                img {
                  height: auto !important;
                  max-height: inherit !important;
                }
              }
            </style>
            
            <meta name="x-apple-disable-message-reformatting">
          <!-- </meta> --><!-- </meta> --><!-- </meta> --><!-- </meta> -->
          </head>
              <body style="margin:0;padding:0;word-spacing:normal;background-color:#ffffff;">
                <div id="editor3" style="margin:0;padding:0;width:100%;background-color:#ffffff;text-align:center;">

            <!--[if mso]>
            <style type="text/css">
              body, table, td { font-family: Calibri, Arial, Helvetica, sans-serif; !important; }
              img { -ms-interpolation-mode:bicubic; }
            </style>
            <![endif]-->
            <center style="width:100%;background:#ffffff;">
            <!--[if mso]>
            <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td align="center">
            <![endif]-->

            <div style="margin:0 auto; max-width:600px;">
              <table role="presentation" cellpadding="0" cellspacing="0" border="0" align="center" width="600" style="width:600px; max-width:600px; margin:0 auto; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">

                <tbody>
                <tr>
                  <td align="center" style="padding:0;">

                    <!-- FIXED 600px CONTAINER -->
                    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">
                      
                      <tbody><tr>
                        <td style="background:#000000; border-top:6px solid #FFFF00; padding:0;">

                          <!-- HEADER ROW -->
                          <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse;">
                            <tbody>
                              <tr>  
                              <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                              <!-- Logo -->
                              <img
                                src="data:image/jpeg;base64,/9j/4AAQSkZJRgABAQEAeAB4AAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCACwAw0DASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD8qqKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACivQvgn8AfHn7Q3itPD/gTw9c61dgqZ51Gy3tEJ+/NKflRevU5OMAE8V+v/wCyX/wSr8B/A/7H4h8em2+IHjSPbIizRE6ZZOOf3UTD96wP8cg7AhFIzQB+fn7Jv/BNT4j/ALSX2PXNVjfwP4Ekw41fUIT594n/AE7QHBcEf8tG2pzkFiMV9gf8OQ/A/wD0UvxB/wCAUFfpSOOBwKWgD81f+HIfgf8A6KX4g/8AAKCj/hyH4H/6KX4g/wDAKCv0qooA/NX/AIch+B/+il+IP/AKCq2qf8EQfCjadcjTvidrMd/sPkNdafE8QfHG4KwOPoa/TOigD+Vu6t3s7maCUYkicowBzyDg1HWh4i/5GDU/+vqX/wBDNZ9ABRRRQAUUUUAFfon+x7/wSs0/9ob4G6T4/wDFHizVPDk2rzzNZWdnbRuDao3lrIxfnLMshHbbtPevhT4XfD7Uvix8RvDXg3SFzqOuahDYQtjIQyOFLt/sqCWPsDX9M3gnwjpvw/8AB+h+GdHh8jStHsobC1j/ALsUSBFz74Uc0Afnf/w5D8D/APRS/EH/AIBQUf8ADkPwP/0UvxB/4BQV+lVFAH8937d37Hjfse/EbRdHstUutd8P6zp/2uz1G6iWNzKjlZoiF4yv7tuO0i180V+7f/BVz4H/APC2f2W9Q12zt/N1rwXN/bMLKPmNsBtukz2URkSH/rgK/CSgAooooA/XDQf+CKfgnVtD06+f4ka/G91bxzlFsoMKWUNgfnV7/hyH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oAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooA//2Q=="
                                alt="Autodesk"
                                width="140"
                                height="30"
                                border="0"
                                padding-left="5"
                                style="display:block;width:140px;height:30px !important;border:0;outline:none;padding-left:5px;text-decoration:none; -ms-interpolation-mode:bicubic;"
                              />
                            </td>

                            </tr>
                              <tr>
                                  <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                                  <!-- Logo -->
                                  <img class="ImgAutodesk" id="logoImgTemp3" src="{{IMAGE_SRC}}" alt="Autodesk" width="600" height="280"
                                  style="display:block;width:600px;height:280px;border:0;outline:none;text-decoration:none;-ms-interpolation-mode:bicubic;" />
                                </td>

                                </tr>
                                  <tr>
                                    <td align="right" valign="middle" style="padding:5px 12px 8px 12px; color:#ffffff; font-size:14px; font-weight:bold; text-align:right;">
                                      GET - Business Systems Engineering
                                    </td>
                                  </tr>
                                </tbody>
                                </table>
                              </td>
                            </tr>

                             <tr>
                              <td>
                                <div class="EditContent" style="font-family: Calibri, Arial, Helvetica, sans-serif; font-size:11px;">

                                  <!-- EMAIL BODY (can remove tag, content remains) -->
                                  <div class="email-body">

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p>Hi All,</p></span>
                                    </div>

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p class="editable-placeholder" contenteditable="true" data-placeholder="Compose your email content here" 
                                        style="margin:0;
                                        font-family:Calibri,Arial,Helvetica,sans-serif;
                                        font-size:11px;
                                        color:#000000;">&nbsp; &nbsp; &nbsp; &nbsp; &nbsp; &nbsp; {Compose your email content here}</p></span>
                                    </div>

                                    <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                                      <span data-teams="true"><p>Thanks & Regards,<br>{Your Name}</p></span>
                                    </div>
                                  </div>

                                </div>
                              </td>
                            </tr>
                            <tr>
                              <td style="padding:8px 8px 8px 8px; background:#d1d1e0;">
                                <div style="font-size:14px;font-family:Calibri,Arial,Helvetica,sans-serif;font-weight:bold;margin:6px 0 6px 0; padding:0;">
                                  What's New
                                </div>
                                <ul style="margin:0; padding:0 0 0 18px; mso-padding-alt:0 0 0 18px;">
                                  <li style="margin:0; padding:0; mso-margin-top-alt:0; mso-margin-bottom-alt:0; line-height:16px;">
                                    {Latest updates}
                                  </li>
                                </ul>
                              </td>
                            </tr>
                            
                            <tr>
                              <td bgcolor="#000000" style="padding: 20px; text-align: center; border-bottom: 6px solid #FFFF00; font-family: Arial, sans-serif; font-size: 12px; color: #ffffff;">
                                  © Autodesk | <a href="https://share.autodesk.com/sites/LegalTopicsToolkits/Shared%20Documents/Global%20Privacy%20Policy/Autodesk%20Global%20Privacy%20Policy_final.pdf" style="color: #ffffff; text-decoration: underline;">Privacy Policy</a><br>
                                  Contact: <span style="color: #FFFF00; font-weight: bold;">Team Pyramid - ESAE.Finance.Team.Pyramid@autodesk.com</span>
                              </td>
                          </tr>

                          </tbody>
                        </table>
                         
                        </td>
                        </tr>
                        </tbody>
                        </table>
                        <!--[endif]---->                 
                  </div>

            <!--[if mso]>
                </td>
              </tr>
            </table>
            <![endif]-->
          </center>
          </div>
              
          <!-- END: Body wrapper DIV -->
        </body>
              </html>
              ` ,

    template4: `
        <!DOCTYPE html>
      <html lang="en" dir="auto" xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
      <head>
      <!--[if !mso]><!-->
      <meta http-equiv="X-UA-Compatible" content="IE=edge">
      <!--<![endif]-->
      <meta name="viewport" content="width=device-width, initial-scale=1">
        <title>Autodesk Quarterly News</title>
        <style>
         #outlook a { padding:0; }
          body { font-family: Calibri, Arial, Helvetica, sans-serif; margin: 0; padding: 0; background: #fff; color: #000; }
          img {display:block;border:0;max-width:100%; height:auto;line-height:100%; outline:none;text-decoration:none;-ms-interpolation-mode:bicubic; width="600"; height="399";}
          .container { max-width: 600px; margin: auto; border: 1px solid #ccc; }
          .header { background: #000; display: flex; height: 180px; border-top: 6px solid #FFFF00; padding: 10px; gap: 10px; color: #fff; }
          .header-left { width: 45%; display: flex; flex-direction: column; justify-content: center; }
          .header-right { width: 55%; }
          .header-right img { width: 100%; height: 100%; object-fit: cover; }
          .title-strip { background: #FFFF00; color: #000; font-size: 15px; font-weight: bold; padding: 4px; display: inline-block; }
          .subtitle, .team { font-size: 14px; font-weight: bold; }
          .hello-message { font-size: 18px; font-weight: bold; text-align: left; padding: 15px 20px; }
          .section-title { background: #000; color: #fff; font-size: 16px; font-weight: bold; padding: 6px 12px; border-top: 6px solid #FFFF00; }
          .label { font-weight: bold; }
          table { width: 100%; border-collapse: collapse; margin: 0 0; }
          th, td {padding: 10px; text-align: left; font-size: 12px; }
          th { background: #000; color: #fff; border-top: 4px solid #FFFF00; }
          .footer { background: #000; color: #fff; text-align: center; padding: 30px; font-size: 12px; border-top: 4px solid #FFFF00; }
          .footer a { color: #FFFF00; }
        </style>
       <!--[if mso]>
    <noscript>
    <xml>
    <o:OfficeDocumentSettings>
      <o:AllowPNG/>
      <o:PixelsPerInch>96</o:PixelsPerInch>
    </o:OfficeDocumentSettings>
    </xml>
    </noscript>
    <![endif]-->
    <!--[if lte mso 11]>
    <style type="text/css">
      .mj-outlook-group-fix { width:100% !important; }
    </style>
    <![endif]-->
    
    
    <style type="text/css">
      @media only screen and (min-width:480px) {
        .mj-column-px-600 { width:600px !important; max-width: 600px; }
        .mj-column-px-300 { width:300px !important; max-width: 300px; }
      }
    </style>
    <style media="screen and (min-width:480px)">
      .moz-text-html .mj-column-px-600 { width:600px !important; max-width: 600px; }
      .moz-text-html .mj-column-px-300 { width:300px !important; max-width: 300px; }
    </style>
    
    <style type="text/css">

    @media only screen and (max-width:479px) {
      table.mj-full-width-mobile { width: 100% !important; }
      td.mj-full-width-mobile { width: auto !important; }
    }
  
    </style>
        <style type="text/css">
      p,
      h1,
      h2,
      h3 {
        font-size: inherit;
        margin: inherit;
      }
        

      .hide-on-mobile {
        display: table !important;
      }

      .show-on-mobile {
        display: none !important;
      }

      @media only screen and (max-width: 480px) {
        .hide-on-mobile {
          display: none !important;
        }
      
        .show-on-mobile {
          display: table !important;
          width: 100% !important;
        }
      }

      @media only screen and (max-width: 480px) {
        .table-element {
          overflow-x: auto;
          max-width: 480px;
        }

        .mj-outlook-group-fix {
          max-width: unset;
          overflow-x: unset;
        }

        .table-element table {
          width: 600px;
          font-size: 16px;
        }

        img {
          height: auto !important;
          max-height: inherit !important;
        }
      }
    </style>
     
    <meta name="x-apple-disable-message-reformatting">
  <!-- </meta> --><!-- </meta> --><!-- </meta> --><!-- </meta> -->
  </head>
      <body style="margin:0;padding:0;word-spacing:normal;background-color:#ffffff;">
        <div id="editor" style="margin:0;padding:0;width:100%;background-color:#ffffff;text-align:center;">

    <!--[if mso]>
    <style type="text/css">
      body, table, td { font-family: Calibri, Arial, Helvetica, sans-serif !important; }
      img { -ms-interpolation-mode:bicubic; }
    </style>
    <![endif]-->
    <center style="width:100%;background:#ffffff;">
    <!--[if mso]>
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
      <tr>
        <td align="center">
    <![endif]-->

    <div style="margin:0 auto; max-width:600px;">
      <table role="presentation" cellpadding="0" cellspacing="0" border="0" align="center" width="600" style="width:600px; max-width:600px; margin:0 auto; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">

        <tbody>
        <tr>
          <td align="center" style="padding:0;">

            <!-- FIXED 600px CONTAINER -->
            <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">
              
              <tbody><tr>
                <td style="background:#000000; border-top:6px solid #FFFF00; padding:0;">

                  <!-- HEADER ROW -->
                  <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px; border-collapse:collapse;">
                    <tbody>
                      <tr>
                        <td style="padding:0;margin:0;background:#000000;color:#ffffff; text-align:left;">
                        <!-- Logo -->
                        <img
                          src="data:image/jpeg;base64,/9j/4AAQSkZJRgABAQEAeAB4AAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCACwAw0DASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD8qqKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACivQvgn8AfHn7Q3itPD/gTw9c61dgqZ51Gy3tEJ+/NKflRevU5OMAE8V+v/wCyX/wSr8B/A/7H4h8em2+IHjSPbIizRE6ZZOOf3UTD96wP8cg7AhFIzQB+fn7Jv/BNT4j/ALSX2PXNVjfwP4Ekw41fUIT594n/AE7QHBcEf8tG2pzkFiMV9gf8OQ/A/wD0UvxB/wCAUFfpSOOBwKWgD81f+HIfgf8A6KX4g/8AAKCj/hyH4H/6KX4g/wDAKCv0qooA/NX/AIch+B/+il+IP/AKCq2qf8EQfCjadcjTvidrMd/sPkNdafE8QfHG4KwOPoa/TOigD+Vu6t3s7maCUYkicowBzyDg1HWh4i/5GDU/+vqX/wBDNZ9ABRRRQAUUUUAFfon+x7/wSs0/9ob4G6T4/wDFHizVPDk2rzzNZWdnbRuDao3lrIxfnLMshHbbtPevhT4XfD7Uvix8RvDXg3SFzqOuahDYQtjIQyOFLt/sqCWPsDX9M3gnwjpvw/8AB+h+GdHh8jStHsobC1j/ALsUSBFz74Uc0Afnf/w5D8D/APRS/EH/AIBQUf8ADkPwP/0UvxB/4BQV+lVFAH8937d37Hjfse/EbRdHstUutd8P6zp/2uz1G6iWNzKjlZoiF4yv7tuO0i180V+7f/BVz4H/APC2f2W9Q12zt/N1rwXN/bMLKPmNsBtukz2URkSH/rgK/CSgAooooA/XDQf+CKfgnVtD06+f4ka/G91bxzlFsoMKWUNgfnV7/hyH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oAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooA//2Q=="
                          alt="Autodesk"
                          width="160"
                          height="35"
                          border="0"
                          style="display:block;width:160px;height:35px;border:0;outline:none;text-decoration:none; -ms-interpolation-mode:bicubic;"
                        />
                      </td>

                      </tr>
                          <tr>
                            <td align="right" valign="middle" style="padding:5px 12px 8px 12px; color:#ffffff;font-size:18px; font-weight:bold; text-align:right;">
                              GET - Business Systems Engineering
                            </td>
                          </tr>
                        </tbody></table>
                      </td>
                    </tr>

                    <tr>
                      <td>
                        <div class="EditContent" style="font-family: Calibri, Arial, Helvetica, sans-serif; font-size:12px;">

                          <!-- EMAIL BODY (can remove tag, content remains) -->
                          <div class="email-body">

                            <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                              <span data-teams="true"><p>Hi All,</p></span>
                            </div>

                            <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                              <span data-teams="true"><p>&nbsp; &nbsp; &nbsp; &nbsp; &nbsp; &nbsp; {Compose your email content here}</p></span>
                            </div>

                            <div style="margin-bottom:12px; font-family: Calibri, Arial, Helvetica, sans-serif;">
                              <span data-teams="true"><p>Thanks & Regards,<br>{Your Name}</p></span>
                            </div>
                          </div>

                        </div>
                      </td>
                    </tr>
                    
                    <tr>
                    <td style="padding:8px 8px 8px 8px; background:#d1d1e0;">
                      <div style="font-size:14px;font-family:Calibri,Arial,Helvetica,sans-serif;font-weight:bold;margin:6px 0 6px 0; padding:0;">
                        What's New
                      </div>
                      <ul style="margin:0; padding:0 0 0 18px; mso-padding-alt:0 0 0 18px;">
                        <li style="margin:0; padding:0; mso-margin-top-alt:0; mso-margin-bottom-alt:0; line-height:16px;">
                          {Latest updates}
                        </li>
                      </ul>
                    </td>
                  </tr>

                    <tr>
                    <td bgcolor="#000000"
                        style="padding: 20px; text-align: center; border-bottom: 6px solid #FFFF00;
                              font-family: Calibri, Arial, Helvetica, sans-serif; font-size: 12px; color: #ffffff;">
                      © Autodesk |
                      <a href="https://share.autodesk.com/sites/LegalTopicsToolkits/Shared%20Documents/Global%20Privacy%20Policy/Autodesk%20Global%20Privacy%20Policy_final.pdf"
                        target="_blank"
                        rel="noopener noreferrer"
                        style="color: #ffffff; text-decoration: underline;">
                        Privacy Policy
                      </a><br>

                      Contact: <span style="color: #FFFF00; font-weight: bold;">Team Pyramid - ESAE.Finance.Team.Pyramid@autodesk.com</span>
                    </td>
                  </tr>

                  </tbody>
                </table>
                
                </td>
                </tr>
                </tbody>
                </table>
                <!--[endif]---->                                    
          </div>

    <!--[if mso]>
        </td>
      </tr>
    </table>
    <![endif]-->
  </center>
  </div>    
  <!-- END: Body wrapper DIV -->
</body>

      </html>
        ` ,
      };


      var oModel = this.getOwnerComponent().getModel();
      oModel.read("/Email_templateSet", {
        success: function (oData) {

          var oTRData = oData.results;
          oTRData.forEach(function (item) {
            var mime = item.MimeType || "";
            var base64Img  = item.ImageBase64 || "";

            base64Img = (base64Img || "").replace(/\s/g, "");

            if (mime && base64Img) {
              item.imageSrc = (base64Img.indexOf("data:") === 0) ? base64Img : ("data:" + mime + ";base64," + base64Img);
            } else {
              item.imageSrc = ""; 
            }
            item.imageName = item.ImageName || item.IMAGENAME || "";
          });

          var obj1 = {
            "ID": "TEMPLATE 1",
            "BODY_TXT": "Default Template 1"
          };
          oTRData.push(obj1);
          var obj2 = {
            "ID": "TEMPLATE 2",
            "BODY_TXT": "Default Template 2"
          };
          oTRData.push(obj2);
          var obj3 = {
            "ID": "TEMPLATE 3",
            "BODY_TXT": "Default Template 3"
          };
          oTRData.push(obj3);
          var obj4 = {
            "ID": "TEMPLATE 4",
            "BODY_TXT": "Default Template 4"
          };
          oTRData.push(obj4);

          var sampleData = new sap.ui.model.json.JSONModel({
            items: []
          });
          this.getView().setModel(sampleData, "trData");
          this.getView().getModel("trData").setData({
            items: oTRData
          });

        }.bind(this),
        error: function (oError) { }
      });

    },

    onTemplateChange: function (oEvent) {
      var sKey = oEvent.getParameter("selectedItem").getKey();
      this.isImage = false;
      this.selectedKey = sKey;

      this.byId("idSaveTemp").setEnabled(true);

      var htmlContent = "";
      var sTemplateKey = "";

      if (sKey === "TEMPLATE 1" || sKey === "TEMPLATE 2" || sKey === "TEMPLATE 3" || sKey === "TEMPLATE 4") {
        if (sKey === "TEMPLATE 1") {
          sTemplateKey = "template2";
        } else if (sKey === "TEMPLATE 2") {
          sTemplateKey = "template4";
        } else if (sKey === "TEMPLATE 3") {
          sTemplateKey = "template3";
        } else if (sKey === "TEMPLATE 4") {
          sTemplateKey = "template1";
        }
        htmlContent = this._templates[sTemplateKey] || "";
        this.selectedKey = sTemplateKey;
      } else {
        var aItems1 = (this.getView().getModel("trData")?.getData()?.items) || [];
        var iIndex = aItems1.map(e => e.ID).indexOf(sKey);
        htmlContent =
          (iIndex > -1 && aItems1[iIndex] && aItems1[iIndex].BODY_HTML) ? aItems1[iIndex].BODY_HTML : "";
      }

      var sImageSrc = "";
      var aItems = (this.getView().getModel("trData")?.getData()?.items) || [];

      if (this._imagePayload && this._imagePayload.MimeType && this._imagePayload.ImageBase64) {
        sImageSrc = "data:" + this._imagePayload.MimeType + ";base64," + this._imagePayload.ImageBase64;
      } else {
        var oSelectedRow = aItems.find(it => it.ID === sKey);
        if (oSelectedRow && oSelectedRow.imageSrc) {
          sImageSrc = oSelectedRow.imageSrc;
        } else {
          var oAny = aItems.find(it => !!it.imageSrc);
          sImageSrc = oAny ? oAny.imageSrc : "";
        }
      }

      var oParser = new DOMParser();
      var oDoc = oParser.parseFromString(htmlContent, "text/html");
      var oElement = oDoc.querySelector(".ImgAutodesk");
      if(oElement) {
        this.isImage = true;
      }

      if (htmlContent) {
        htmlContent = htmlContent.replaceAll("{{IMAGE_SRC}}", sImageSrc || "");
      }
      const editableWrapper = `
        <div contenteditable="true" style="outline:none;">
          ${htmlContent}
        </div>
      `;

      this.byId("htmlCodeViewer").setValue(htmlContent);
      this.byId("htmlRenderer").setContent(""); // clear
      this.byId("htmlRenderer").setContent(editableWrapper);

      setTimeout(() => {
        const editorDiv = document.getElementById("editor1") || document.getElementById("editor") || document.getElementById("editor2") || document.getElementById("editor3");
        if (editorDiv) {
          editorDiv.addEventListener("keyup", () => this._updateHTMLCode(editorDiv));
          editorDiv.addEventListener("input", () => this._updateHTMLCode(editorDiv));
        }

        const img = document.getElementById("logoImg");
        const img1 = document.getElementById("logoImgTemp1");
        const img2 = document.getElementById("logoImgTemp3");

        if (img) {
          img.src = sImageSrc || "";
        } else if(img1) {
          img1.src = sImageSrc || "";
        } else if(img2) {
          img2.src = sImageSrc || "";
        }

        if (editorDiv) {
          this._updateHTMLCode(editorDiv);
        }
      }, 100);
    },

    _updateHTMLCode: function (editorDiv) {
      const updatedHTML = editorDiv.outerHTML;
      const wrappedHTML = `
        <!DOCTYPE html>
        <html>
        <head>
          <title>Editable HTML</title>
        </head>
        <body>
          ${updatedHTML}
        </body>
        </html>
      `.trim();

      this.byId("htmlCodeViewer").setValue(wrappedHTML);

    },

    _formatHTML: function (html) {
      const div = document.createElement("div");
      div.innerHTML = html.trim();
      return this._prettify(div, 0).trim();
    },

    _prettify: function (node, level) {
      let result = "";
      const indent = "  ".repeat(level);

      for (let child of node.childNodes) {
        if (child.nodeType === 3) { // Text node
          const trimmed = child.textContent.trim();
          if (trimmed) result += `${indent}${trimmed}\n`;
        } else if (child.nodeType === 1) { // Element
          const tag = child.tagName.toLowerCase();
          const attrs = Array.from(child.attributes)
            .map(attr => `${attr.name}="${attr.value}"`)
            .join(" ");
          result += `${indent}<${tag}${attrs ? " " + attrs : ""}>\n`;
          result += this._prettify(child, level + 1);
          result += `${indent}</${tag}>\n`;
        }
      }

      return result;
    },

    _updateLogoInEditor: function (sDataUri) {
      var img = document.getElementById("logoImg");
      if (img) {
        img.src = sDataUri || "";
      }

      var editorDiv = document.getElementById("editor1") || document.getElementById("editor") || document.getElementById("editor2") || document.getElementById("editor3");
      if (editorDiv) {
        this._updateHTMLCode(editorDiv); // keep code viewer in sync
      }
    },

    onSaveTemplate: function () {
      var that = this;

      // Create dialog only once (reuse)
      if (!this._oSaveDialog) {

        // Store references for easy visibility toggle
        this._oLabelUpload = new sap.m.Label({
          id: this.createId("idLabelUpload"),
          text: "Image Upload :",
          design: "Bold",
          visible: false
        });

        this._oLabelImgUpload = new sap.m.Label({
          id: this.createId("idLabelImgFormat"),
          text: "Accepted file types: PNG, JPG, JPEG, BMP",
          visible: false
        });

        this._oFileUpload = new sap.ui.unified.FileUploader({
          id: this.createId("idFileUpload"),
          name: "imageUploader",
          visible: false,
          uploadOnChange: false,
          fileType: ["jpg", "jpeg", "png", "bmp"],
          mimeType: ["image/jpeg", "image/png", "image/bmp"],
          buttonText: "Browse",
          placeholder: "Choose an image file",
          change: function (oEvent) {
            var oFile = oEvent.getParameter("files") && oEvent.getParameter("files")[0];

            that._imagePayload = null;

            if (!oFile) {
              return;
            }

            if (!oFile.type || oFile.type.indexOf("image/") !== 0) {
              sap.m.MessageBox.error("Please select a valid image file.");
              return;
            }

            that._fileToBase64(oFile)
              .then(function (sBase64) {

                var sDataUri = "data:" + oFile.type + ";base64," + sBase64;

                that._imagePayload = {
                  ImageName: oFile.name,
                  MimeType: oFile.type,
                  ImageBase64: sBase64
                };

                if (typeof that._updateLogoInEditor === "function") {
                  that._updateLogoInEditor(sDataUri);
                }

                sap.m.MessageToast.show("Image ready.");
              })
              .catch(function (err) {
                sap.m.MessageBox.error(
                  "Failed to read file: " + (err && err.message ? err.message : err)
                );
              });
          }
        });

        this._oSaveDialog = new sap.m.Dialog({
          title: "Save Template",
          contentWidth: "400px",
          class: "sapUiMediumMarginTop",
          content: [
            new sap.m.Label({ text: "Template ID : ZEU", design: "Bold" }),
            new sap.m.Input(this.createId("templateId1"), { width: "50%" }),

            new sap.m.Label({ text: "Description :", design: "Bold" }),
            new sap.m.Input(this.createId("description"), { width: "100%" }),

            new sap.m.Label({ text: "Team Name :", design: "Bold" }),
            new sap.m.Input(this.createId("teamname"), { width: "100%" }),
            this._oLabelUpload,
            this._oFileUpload,
            this._oLabelImgUpload
          ],

          beginButton: new sap.m.Button({
            text: "Save",
            press: function () {
              var sTeam = that.byId("teamname").getValue();

              if (!sTeam) {
                sap.m.MessageBox.error("Team Name is required. Please upload image.");
                that._oLabelUpload.setVisible(true);
                that._oFileUpload.setVisible(true);
                that._oLabelImgUpload.setVisible(true);
                return;
              }
              that.onSaveData();
              that._oSaveDialog.close();
            }
          }),

          endButton: new sap.m.Button({
            text: "Cancel",
            press: function () {
              that._oSaveDialog.close();
            }
          }),
          afterClose: function () {
            this.destroy();
            that._oSaveDialog = null; 
            that._oLabelUpload = null; 
            that._oFileUpload = null;   
            that._oLabelImgUpload = null;
          }
        });
        this.getView().addDependent(this._oSaveDialog);
      }
      this._imageUploadVisibility();
      this._oSaveDialog.open();
    },

    _imageUploadVisibility: function(){
      if (!this._oSaveDialog) 
      return;

      const oLabel = this._oSaveDialog.getContent().find(c => c.getId && c.getId().includes("idLabelUpload"));
      const oUploader = this._oSaveDialog.getContent().find(c => c.getId && c.getId().includes("idFileUpload"));
      const oImgUploader = this._oSaveDialog.getContent().find(c => c.getId && c.getId().includes("idLabelImgFormat"));
      
      if(this.isImage) {
        oLabel.setVisible(true);
        oUploader.setVisible(true);
        oImgUploader.setVisible(true);
      } else {
        oLabel.setVisible(false);
        oUploader.setVisible(false);
        oImgUploader.setVisible(false);
      }
    },

    onSaveData: function () {

      var wrappedHTML;
      if (document.getElementById("editor")) {

        var editorEl = document.getElementById("editor");
        var newHTML = editorEl ? editorEl.innerHTML : "";
        wrappedHTML = `
      <!DOCTYPE html>
        <html lang="en">
        <head>
          <meta charset="UTF-8" />
          <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
          <title>Autodesk Quarterly News</title>
          <style>
            body { font-family: Calibri, Arial, Helvetica, sans-serif; margin: 0; padding: 0; background: #fff; color: #000; }
            table { width: 100%; border-collapse: collapse; margin: 0 0; }
            th, td { padding: 10px; text-align: left; font-size: 12px; }
            th { background: #000; color: #fff; border-top: 4px solid #FFFF00; }
          </style>
        </head>
        <body>
        ${newHTML}
      </body>
      </html>`;
      }
      else if (document.getElementById("editor1") ||document.getElementById("editor2") || document.getElementById("editor3") ) {
        var newHTML;
        if(document.getElementById("editor1")) {
          newHTML = document.getElementById("editor1").outerHTML;
        } else if(document.getElementById("editor2")) {
          newHTML = document.getElementById("editor2").outerHTML;
        } else if(document.getElementById("editor3")) {
          newHTML = document.getElementById("editor3").outerHTML;
        }
        wrappedHTML = `
        <!DOCTYPE html>
        <html lang="en">
        <head>
          <meta charset="UTF-8" />
          <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
          <title>Autodesk Quarterly News</title>
          <style>
            body { font-family: Calibri, Arial, Helvetica, sans-serif; margin: 0; padding: 0; background: #fff; color: #000; }
            table { width: 100%; border-collapse: collapse; margin: 0 0; }
            th, td { padding: 10px; text-align: left; font-size: 12px; }
            th { background: #000; color: #fff; border-top: 4px solid #FFFF00; }
          </style>
        </head>
        <body>
          ${newHTML}
        </body>
        </html>`; 

      } 
      const templateId = 'ZEU' + this.byId("templateId1").getValue().toUpperCase();
      const description = this.byId("description").getValue();
      const teamname = this.byId("teamname").getValue();
      const htmlValue = wrappedHTML;
      //const htmlValue = this.getView().byId("htmlCodeViewer").getValue();
      //const htmlValue = document.getElementById("email-root").outerHTML;
      const html = document.getElementById("liveEditor")?.innerHTML || "";

      // Do something with the data (e.g., send to backend)
      // console.log("Saving Template:", { templateId, version, language, html });

      var oEmailData = {}
      oEmailData.ID = templateId
      oEmailData.VERSION = "1"
      oEmailData.LANGU = "EN"
      oEmailData.SUBJECT = description
      oEmailData.BODY_TXT = teamname
      oEmailData.BODY_HTML = htmlValue
      if(this._imagePayload) {
        oEmailData.ImageName = this.removeSpecialCharFileName(this._imagePayload.ImageName);
        oEmailData.MimeType = this._imagePayload.MimeType
        oEmailData.ImageBase64 = this._imagePayload.ImageBase64 
      } else {
        oEmailData.ImageName = ""
        oEmailData.MimeType = ""
        oEmailData.ImageBase64 = ""
      }

      this.getView().getModel().create("/Email_templateSet", oEmailData, {
        success: function (data) {
          // MessageToast.show("Template Saved Successfully");
        },
        error: function (data) {
          // MessageToast.show(data);
        },
      });

      sap.m.MessageToast.show("Template saved successfully!");
    },
    removeSpecialCharFileName: function (fileName) {
    if (!fileName) return "";

    return fileName
      .replace(/\s+/g, "_")           // spaces → _
      .replace(/[()\-]/g, "")         // remove ( ) -
      .replace(/[^a-zA-Z0-9._]/g, ""); // remove all other special chars
    },

  _fileToBase64: function (oFile) {
      return new Promise(function (resolve, reject) {
        var reader = new FileReader();

        reader.onload = function (e) {
          // e.target.result looks like: "data:image/png;base64,AAAA...."
          var sResult = e.target.result || "";
          var sBase64 = sResult.includes(",") ? sResult.split(",")[1] : sResult; // keep only base64 part
          resolve(sBase64);
        };

        reader.onerror = function () {
          reject(new Error("FileReader error"));
        };

        reader.readAsDataURL(oFile);
      });
    },

    _callUploadService: function () {
      var that = this;

      if (!this._imagePayload) {
        sap.m.MessageBox.warning("Please choose an image first.");
        return;
      }

      // Example: OData v2 create (adjust entity set name + model name)
      var oModel = this.getView().getModel(); // or this.getOwnerComponent().getModel("yourModel")

      var oPayload = {
        ImageName: this._imagePayload.fileName,
        MimeType: this._imagePayload.mimeType,
        ImageBase64: this._imagePayload.base64
      };

      // Optional: show busy
      this.getView().setBusy(true);

      oModel.create("/Email_templateSet", oPayload, {
        success: function () {
          that.getView().setBusy(false);
          sap.m.MessageToast.show("Image uploaded successfully.");
          that.oUploadDialog.close();
        },
        error: function (oErr) {
          that.getView().setBusy(false);
          sap.m.MessageBox.error("Upload failed.");
        }
      });
    }
  });
});