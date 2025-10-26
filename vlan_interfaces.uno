'	@author		Matthias Drobny, drobny.iT
'	@date		2018-08-28
'	@version	1.0

Const VLANMATRIXSHEET="Port2VLAN", CONFIGSHEET="Standardwerte", VLANMATRIXSTARTCOL=3, VLANMATRIXSTARTROW=8, MAXARRAY=100, CONFIGOUTPUTRANGE="AG9:AG9999"
Dim iOutputCnt As Integer


Sub Ubiquiti
	vlans = GetVlans
	ifs = GetIfs
	cntVlan = UBound(vlans)
	cntIfs = UBound(ifs)

	vlan2ifs = VLAN2Interfaces(cntVlan, cntIfs)

'	oSheet		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET)
'	oSheetConf	= ThisComponent.getSheets().getByName(CONFIGSHEET)
	
	DeleteConfigColumn
	SwName		= GetDeviceName()
	IPv4Addr	= GetDeviceIPv4()
	MgmtVLAN	= GetDeviceMgmtVLAN()

	SetOutput("hostname "& chr(34) & SwName & chr(34))

	SetOutput("network mgmt_vlan " & MgmtVLAN)
	SetOutput("network protocol none")
	SetOutput("y")
	SetOutput("network parms " & IPv4Addr & " " & GetNetmaskDotted(GetDefaultIPv4Netmask()) & " " &  GetIPAddr(IPv4Addr, "gw"))

	SetOutput("configure")
	SetOutput("snmp trap link-status all")
	SetOutput("snmp-server sysname " & chr(34) & SwName & chr(34))
	SetOutput("snmp-server location " & chr(34) & GetDeviceLocation() & chr(34))
	SetOutput("snmp-server community " & chr(34) & "private" & chr(34) & " rw ipaddress 127.0.0.1")
	SetOutput("snmp-server host " & GetIPAddr(IPv4Addr, "zabbix") & " informs " & chr(34) & "public" & chr(34))

	SetOutput("crypto key generate rsa")
	SetOutput("crypto key generate dsa")
	SetOutput("crypto certificate generate")
	SetOutput("exit")
	SetOutput("ip ssh server enable")
	SetOutput("ip ssh protocol 2")
	SetOutput("no ip http server")
	SetOutput("no ip telnet server enable")
	SetOutput("ip http secure-server")

	SetOutput("vlan database")
	For iVlan  = 0 To cntVlan-1
		SetOutput("vlan " & vlans(iVlan))
		SetOutput("vlan name " & vlans(iVlan) & " " & chr(34) &GetVlanName(iVlan) & chr(34))
	Next
	SetOutput("exit")
	
	SetOutput("configure")
	SetOutput("line console")
	SetOutput("exit")
	SetOutput("line telnet")
	SetOutput("exit")
	
	for iifc = 0 To cntIfs-1
		SetOutput("interface " & ifs(iifc))
		SetOutput("description '" & GetIfDescription(iifc) & "'")
		TaggedVlans = ""
		For iVlan  = 0 To cntVlan-1

			if vlan2ifs(iifc, iVlan)="U" Then
				SetOutput("vlan pvid " & vlans(iVlan))
				SetOutput("vlan participation include " & vlans(iVlan))
			ElseIf vlan2ifs(iifc, iVlan)="T" Then
				SetOutput("vlan tagging " & vlans(iVlan))
				SetOutput("vlan participation include " & vlans(iVlan))
			Else

			End If
		Next
		SetOutput("exit")
	Next
	SetOutput("exit")
End Sub

Sub Mikrotik
	vlans = GetVlans
	ifs = GetIfs
	cntVlan = UBound(vlans)
	cntIfs = UBound(ifs)

	vlan2ifs = VLAN2Interfaces(cntVlan, cntIfs)

	DeleteConfigColumn
	SwName		= GetDeviceName()
	IPv4Addr	= GetDeviceIPv4()
	MgmtVLAN	= GetDeviceMgmtVLAN()
	DnsServer	= GetDnsServers(2)

	for iifc = 0 To cntIfs-1
		SetOutput("/interface set comment=" & chr(34) & GetIfDescription(iifc) & chr(34) & " [find name="& ifs(iifc) &"]")
	Next

	For iVlan  = 0 To cntVlan-1
		SetOutput("/interface bridge add name=br-v" & vlans(iVlan) & " comment="  & chr(34) &  GetVlanName(iVlan)  & chr(34) & " vlan-filtering=no protocol-mode=none pvid=" & vlans(iVlan))
		for iifc = 0 To cntIfs-1
			if vlan2ifs(iifc, iVlan)="U" Then
				SetOutput("/interface bridge port set bridge=br-v" & vlans(iVlan) & " [find interface="& ifs(iifc) &"]")
			ElseIf vlan2ifs(iifc, iVlan)="T" Then
				SetOutput("/interface vlan add interface=" & ifs(iifc) & " name=" & ifs(iifc) &"-v" & vlans(iVlan) & " vlan-id=" & vlans(iVlan))
				SetOutput("/interface bridge port add bridge=br-v" & vlans(iVlan) & " interface=" & ifs(iifc) &"-v" & vlans(iVlan))
			Else

			End If
		Next
'		SetOutput("/interface bridge vlan set vlan-ids=" & vlans(iVlan) & " [find bridge=br-v" & vlans(iVlan) & "]")
	Next
'	oSheet		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET)
'	oSheetConf	= ThisComponent.getSheets().getByName(CONFIGSHEET)
	SwName		= GetDeviceName()
	SetOutput("/system identity set name="& chr(34) & SwName & chr(34))

	SetOutput("/ip address add address=" & IPv4Addr & "/" & GetDefaultIPv4Netmask() & " network=" & GetIPAddr(IPv4Addr, "network") & " interface=br-v" & MgmtVLAN)
	SetOutput("/ip pool add name=dhcp-pool-v" & MgmtVLAN & " ranges=" & GetIPAddr(IPv4Addr, "dhcp-start") & "-" & GetIPAddr(IPv4Addr, "dhcp-end"))
	SetOutput("/ip dhcp-server add name=dhcp address-pool=dhcp-pool-v" & MgmtVLAN & " interface=br-v" & MgmtVLAN & " lease-time=" & GetDefaultDhcpLeasetimeSeconds() &"s")
	SetOutput("/ip dhcp-server network add address=" & GetIPAddr(IPv4Addr, "network") & "/" & GetDefaultIPv4Netmask() & " gateway=" & GetIPAddr(IPv4Addr, "gw") &" dns-server=" & Join(DnsServer, ",") & " domain=" & GetDefaultDnsDomain())	
	SetOutput("/ip dns set servers=" & GetIPAddr(IPv4Addr, "server"))
	SetOutput("/ip route add dst-address=0.0.0.0/0 gateway=" & GetIPAddr(IPv4Addr, "server"))
	SetOutput("/ip neighbor discovery-settings set discover-interface-list=none")

	SetOutput("/system ntp client set enabled=yes server-dns-names=" & GetDefaultNtpPoolname())
	SetOutput("/system clock set time-zone-name=" & GetDefaultNtpTimezone())	
	SetOutput("/snmp set contact="& chr(34) & GetSnmpContact & chr(34) & " location="& chr(34) & GetDeviceLocation & chr(34) & " src-address="& GetDeviceIPv4 & " enabled=yes trap-community=" & GetSnmpCommunity & " trap-target=" & GetIPAddr(IPv4Addr, "zabbix"))

	SetOutput("/certificate add name=LocalCA common-name=LocalCA key-usage=key-cert-sign,crl-sign days-valid=3650 trusted=yes subject-alt-name=email:" & GetSnmpContact & " country=DE state=Thueringen locality=Gera organization=" & chr(34) & "Buergernetz Gera-Greiz e.V." & chr(34) & " unit=Backbone")
	SetOutput("/certificate add name=Webfig common-name=" & GetDeviceName() & " trusted=yes days-valid=1825 subject-alt-name=IP:"& IPv4Addr & " country=DE state=Thueringen locality=Gera organization=" & chr(34) & "Buergernetz Gera-Greiz e.V." & chr(34) & " unit=Backbone")


	SetOutput("# NOTSET /certificate sign LocalCA")
	SetOutput("# NOTSET /certificate sign Webfig ca=LocalCA")
	SetOutput("# NOTSET /ip service set www-ssl certificate=Webfig disabled=no")
	
	
	SetOutput("# NOTSET /user set 0 password=" & chr(34) & "admin" & chr(34))
	SetOutput("# NOTSET /ip service disable telnet,ftp,www,api,api-ssl")
	
End Sub

Sub SetOutput(sOut As String)
	oSheet		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET)
	oCell		= oSheet.getCellByPosition(32, 8+iOutputCnt)
	oCell.setString(sOut)
	iOutputCnt = iOutputCnt + 1
End Sub

Function GetParsedIPv4(sAddr As String) As Variant
	GetParsedIPv4() = Split(sAddr, ".")
End Function

Function GetIPAddr(sSrc As String,sType as String) As String
	ipArr = GetParsedIPv4(sSrc)
	If sType="gw" Then
		ipArr(3) = GetDefaultIPv4GwByte()
	ElseIf sType="server" Then
		ipArr(3) = GetDefaultIPv4ServerByte()
	ElseIf sType="dhcp-start" Then
		ipArr(3) = GetDefaultDhcpStartByte()
	ElseIf sType="dhcp-end" Then
		ipArr(3) = GetDefaultDhcpEndByte()
	ElseIf sType="zabbix" Then
		ipArr(3) = GetDefaultIPv4ZabbixByte()
	ElseIf sType="network" Then
		ipArr(3) = "0"
	Else
	End if
	Redim Preserve ipArr(3)
	GetIPAddr = Join(ipArr, ".")
End Function

Function VLAN2Interfaces(cntVlan As Integer, cntIfs As Integer) As Variant
	oSheet		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET)
	Dim sVar(cntIfs, cntVlan) As String
	oCols() = oSheet.getCellRangeByPosition(VLANMATRIXSTARTCOL, VLANMATRIXSTARTROW, VLANMATRIXSTARTCOL+cntIfs-1, VLANMATRIXSTARTROW+cntVlan-1).getDataArray()
	for iCol = 0 To cntIfs-1
		For iRow  = 0 To cntVlan-1
			sVar(iCol, iRow) = oCols(iRow)(iCol)
		Next
	Next
	VLAN2Interfaces = sVar
End Function

Function GetVlans As Variant
	Dim   MyArray(MAXARRAY)
	oSheet		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET)
	oCell		= oSheet.getCellByPosition(VLANMATRIXSTARTCOL-1, VLANMATRIXSTARTROW)
	iCount		= 0
	While oCell.getValue()<>0
		MyArray(iCount) = oCell.getValue()

		iCount	= iCount + 1
		oCell	= oSheet.getCellByPosition(VLANMATRIXSTARTCOL-1, VLANMATRIXSTARTROW+iCount)
	Wend
	Redim Preserve MyArray(iCount)
	GetVlans=MyArray()
End Function

Function GetIfs As Variant
	Dim   MyArray(MAXARRAY) as Variant
	Dim prefix As String
	iCount		= 0
	oCell		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(VLANMATRIXSTARTCOL, VLANMATRIXSTARTROW-2)
	cellHeader	= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(VLANMATRIXSTARTCOL, VLANMATRIXSTARTROW-3)

	While oCell.getValue()<>0
		if(cellHeader.getString()<>"") Then
			prefix = cellHeader.getString()
		End if

		MyArray(iCount) = prefix & oCell.getValue()
		iCount	= iCount + 1
		oCell	= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(VLANMATRIXSTARTCOL+iCount, VLANMATRIXSTARTROW-2)
		cellHeader	= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(VLANMATRIXSTARTCOL+iCount, VLANMATRIXSTARTROW-3)
	Wend
	Redim Preserve MyArray(iCount)
	GetIfs = MyArray()
End Function

Function GetVlanName(vlanIndex As Integer) As String
	GetVlanName	= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(VLANMATRIXSTARTCOL-2, VLANMATRIXSTARTROW+vlanIndex).getString()
End Function

Function GetIfDescription(ifIndex As Integer) As String
	GetIfDescription = ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(VLANMATRIXSTARTCOL+ifIndex, VLANMATRIXSTARTROW-1).getString()
End Function

Function GetNetmaskCIDR(sMask As String) As Integer
	GetNetmaskCIDR = 0
End Function


Function GetNetmaskDotted(iCIDR As Integer) As String
	If iCIDR=24 Then
		GetNetmaskDotted = "255.255.255.0"
	Else
		GetNetmaskDotted = "UNDEFINED"
	End If
End Function

' Device data
Function GetDeviceName() As String
	GetDeviceName		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(2, 1).getString()
End Function
Function GetDeviceIPv4() As String
	GetDeviceIPv4		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(2, 2).getString()
End Function
Function GetDeviceMgmtVLAN() As String
	GetDeviceMgmtVLAN		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(2, 3).getString()
End Function
Function GetDeviceLocation() As String
	GetDeviceLocation		= ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellByPosition(2, 4).getString()
End Function


' IPv4 network data
Function GetDefaultIPv4GwByte() As String
	GetDefaultIPv4GwByte		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(2, 3).getString()
End Function
Function GetDefaultIPv4ServerByte() As String
	GetDefaultIPv4ServerByte		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(2, 4).getString()
End Function
Function GetDefaultIPv4Netmask() As String
	GetDefaultIPv4Netmask		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(2, 5).getString()
End Function
Function GetDefaultIPv4ZabbixByte() As String
	GetDefaultIPv4ZabbixByte		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(2, 6).getString()
End Function

' DNS
Function GetDefaultDnsDomain() As String
	GetDefaultDnsDomain		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(5, 3).getString()
End Function
Function GetDefaultDnsDns1() As String
	GetDefaultDnsDns1		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(5, 4).getString()
End Function
Function GetDefaultDnsDns2() As String
	GetDefaultDnsDns2		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(5, 5).getString()
End Function
Function GetDefaultDnsDns3() As String
	GetDefaultDnsDns3		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(5, 6).getString()
End Function

' NTP
Function GetDefaultNtpTimezone() As String
	GetDefaultNtpTimezone		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(8, 3).getString()
End Function
Function GetDefaultNtpPoolname() As String
	GetDefaultNtpPoolname		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(8, 4).getString()
End Function
Function GetDefaultNtpNtp1() As String
	GetDefaultNtpNtp1		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(8, 5).getString()
End Function
Function GetDefaultNtpNtp2() As String
	GetDefaultNtpNtp2		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(8, 6).getString()
End Function
Function GetDefaultNtpNtp3() As String
	GetDefaultNtpNtp3		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(8, 7).getString()
End Function

' DHCP server
Function GetDefaultDhcpStartByte() As String
	GetDefaultDhcpStartByte		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(11, 3).getString()
End Function
Function GetDefaultDhcpEndByte() As String
	GetDefaultDhcpEndByte		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(11, 4).getString()
End Function
Function GetDefaultDhcpLeasetimeSeconds() As String
	GetDefaultDhcpLeasetimeSeconds		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(11, 5).getString()
End Function

Function GetDnsServers(Max As Integer) As Variant
	Dim   MyArray(MAXARRAY) as Variant
	i = 0
	cnt = -1

	While ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(5, 4+i).getString() <> ""
		If i<Max Then
			cnt = cnt+1
			MyArray(cnt) = ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(5, 4+i).getString()
		End If
		i = i+1
	Wend
	Redim Preserve MyArray(cnt)
	GetDnsServers = MyArray
End Function

' SNMP
Function GetSnmpContact() As String
	GetSnmpContact		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(13, 3).getString()
End Function
Function GetSnmpCommunity() As String
	GetSnmpCommunity		= ThisComponent.getSheets().getByName(CONFIGSHEET).getCellByPosition(13, 4).getString()
End Function

Sub DeleteConfigColumn
	ThisComponent.getSheets().getByName(VLANMATRIXSHEET).getCellRangeByName( CONFIGOUTPUTRANGE ).clearContents( 5 )
End Sub
