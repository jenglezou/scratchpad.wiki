		<html>
		<head>
		<title>Demo: Sending an XML Request Programatically</title>
		<HTA:APPLICATION
		  APPLICATIONNAME="Demo: Sending an XML Request Programatically"
		  ID="DemoSendingAnXMLRequestProgramatically"
		  VERSION="1.0"/>
		</head>
		
		<script language="VBScript">
		
		Dim oXMLRequest, oXMLResponse, oURL
		
		'Dim stringXML
		'stringXML = "<soap12:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap12=""http://www.w3.org/2003/05/soap-envelope"">" & _
		'            " <soap12:Body> <GetPermissionByIdentifier xmlns=""http://titlelookup.cla.co.uk/public/lookupapi/v1/""> <RequestParameters> <RequestParameters xmlns=""""> <RequestSystem>CLALive</RequestSystem> <SenderName>Alex</SenderName> <MessageId>103</MessageId> <Identifier>0-306-40615-2</Identifier> <LicenceType>136</LicenceType> <UsageType>2</UsageType> <CountryCode>1</CountryCode> </RequestParameters> </RequestParameters> </GetPermissionByIdentifier> </soap12:Body></soap12:Envelope>"
		
		Sub Window_OnLoad
		  'This method will be called when the application loads
		  'Add your code here
		
		  Set oURL = document.getElementById("URL")
		  Set oXMLRequest = document.getElementById("XMLRequest")
		  Set oXMLResponse = document.getElementById("XMLResponse")
		  
		  oURL.value = "http://azurepermissionstest.cla.co.uk/lookupapi12"
		  oXMLRequest.Value = replace("<soap12:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap12=""http://www.w3.org/2003/05/soap-envelope"">" & _
		            " <soap12:Body> <GetPermissionByIdentifier xmlns=""http://titlelookup.cla.co.uk/public/lookupapi/v1/""> <RequestParameters> <RequestParameters xmlns=""""> <RequestSystem>CLALive</RequestSystem> <SenderName>Alex</SenderName> <MessageId>103</MessageId> <Identifier>0-306-40615-2</Identifier> <LicenceType>136</LicenceType> <UsageType>2</UsageType> <CountryCode>1</CountryCode> </RequestParameters> </RequestParameters> </GetPermissionByIdentifier> </soap12:Body></soap12:Envelope>", _
		            "> <", ">" & vbNewLine & "<")
		
		  
		End Sub
		
		Sub OnClickButtonSend()
		
		msgbox "URL: " & oURL.Value & VBNEWLINE & "Request: " & oXMLRequest.value
		
			Set httpRequest = CreateObject("MSXML2.ServerXMLHTTP.6.0")
			msgbox "httpRequest.Open:" & httpRequest.Open("POST", oURL.Value, False)
			httpRequest.SetRequestHeader "Content-Type", "text/xml"
			httpRequest.setRequestHeader "Content-Length", Len(oXMLRequest.value)
			httpRequest.Send oXMLRequest.value
		
		
			If httpRequest.status = 200 Then
			    TextResponse = httpRequest.responseText
			    oXMLResponse.value =  Replace(TextResponse, "><", ">" & vbNewLine & "<")
			    'XMLResponse = httpRequest.responseXML
			    'StreamResponse = httpRequest.responseStream
			Else
			    ' Handle missing response or other errors here
			End If
		
			Set httpRequest = Nothing
		
		
		
		  'This method will be called when button "Send" is clicked
		  'Add your code here
		End Sub
		</script>
		
		<body bgcolor="white">
		
		<!--Add your controls here-->
		
		<input type="text" name="URL" id="URL" size="100"> <p/>
		<textarea name="XMLRequest" id="XMLRequest" rows="20" cols="80">Put your request XML here</textarea>
		&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
		<textarea name="XMLResponse" id="XMLResponse" rows="20" cols="80"></textarea><p/>
		<input type="button" name="Send" id="Send" value="Send" onclick="OnClickButtonSend">
		<!--{{InsertControlsHere}}-Do not remove this line-->
		</body>
		</html>
