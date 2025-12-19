<%
'-----------------------------------------------------
' ´y­z: AspµL„o¥ó¤W¶Ç„C¶i«×±ø
' §@ªÌ: Ä_¥É(www.webuc.net)
' ³sµ²: www.pspsoft.com, www.cnforums.net, blog.joycode.com, www.cnblogs.com, www.51js.com
' ª©¥»: 1.0 Beta
' ª©Åv: ¥»§@«~¥i§K¶O¨Ï¥Î¡A¦ý¬Oˆ[¤Å²¾°£ª©Åv«H®§
' ±ÀÂË¡Gasp.net¤W¶Ç„o¥ó(http://www.upload4asp.net/)
'-----------------------------------------------------

Dim DoteyUpload_SourceData

Class DoteyUpload
	
	Public Files
	Public Form
	Public MaxTotalBytes
	Public Version
	Public ProgressID
	Public ErrMsg
	
	Private BytesRead
	Private ChunkReadSize
	Private Info
	Private Progress

	Private UploadProgressInfo
	Private CrLf

	Private Sub Class_Initialize()
		Set Files = Server.CreateObject("Scripting.Dictionary")	' ¤W¶Ç¤å¥ó¶°¦X
		Set Form = Server.CreateObject("Scripting.Dictionary")	' ªí³æ¶°¦X
		UploadProgressInfo = "DoteyUploadProgressInfo"  ' ApplicationªºKey
		MaxTotalBytes = 1 *1024 *1024 *1024 ' ¹w³]³Ì¤j1G
		ChunkReadSize = 64 * 1024	' ¤À¶ô¤j¤p64K
		CrLf = Chr(13) & Chr(10)	' ´«¦æ

		Set DoteyUpload_SourceData = Server.CreateObject("ADODB.Stream")
		DoteyUpload_SourceData.Type = 1 ' ¤G¶i¨î¬y
		DoteyUpload_SourceData.Open

		Version = "1.0 Beta"	' ª©¥»
		ErrMsg = ""	' ¿ù»~°T®§
		Set Progress = New ProgressInfo

	End Sub

	' ±N¤å¥ó¨Ì¾Ú¨ä¤å¥ó¦W²Î¤@«O¦s¦b¬Y¸ô®|¤U
	Public Sub SaveTo(path)
		
		Upload()	' ¤W¶Ç

		if right(path,1) <> "/" then path = path & "/" 

		' ¹M¾ú©Ò¦³¤w¤W¶Ç¤å¥ó
		For Each fileItem In Files.Items			
			fileItem.SaveAs path & fileItem.FileName
		Next

		' «O¦s…C§ô¦Z§ó·s¶i«×«H®§
		Progress.ReadyState = "complete" '¤W¶Ç…C§ô
		UpdateProgressInfo progressID

	End Sub

	' ¤ÀªR¤W¶Çªº¼Æ¾Ú¡A¨Ã«O¦s¨ì¬ÛÃö¶°¦X¤¤
	Public Sub Upload ()

		Dim TotalBytes, Boundary
		TotalBytes = Request.TotalBytes	 ' Á`¤j¤p
		If TotalBytes < 1 Then
			Raise("µL¼Æ¾Ú¶Ç¤J")
			Exit Sub
		End If
		If TotalBytes > MaxTotalBytes Then
			Raise("±z¥Ø«e¤W¶Çªº¤j¤p¬°" & TotalBytes/1000 & " K¡A³Ì¤j¤¹³\¬°" & MaxTotalBytes/1024 & "K")
			Exit Sub
		End If
		Boundary = GetBoundary()
		If IsNull(Boundary) Then 
			Raise("¦pªGform¤¤•Ê¦³¥]¬Amultipart/form-data¤W¶Ç¬OµL®Äªº")
			Exit Sub	 ''¦pªGform¤¤•Ê¦³¥]¬Amultipart/form-data¤W¶Ç¬OµL®Äªº
		End If
		Boundary = StringToBinary(Boundary)
		
		Progress.ReadyState = "loading" '¶}©l¤W¶Ç
		Progress.TotalBytes = TotalBytes
		UpdateProgressInfo progressID

		Dim DataPart, PartSize
		BytesRead = 0

		'´`Àô¤À¶ôÅª¨ú
		Do While BytesRead < TotalBytes

			'¤À¶ôÅª¨ú
			PartSize = ChunkReadSize
			if PartSize + BytesRead > TotalBytes Then PartSize = TotalBytes - BytesRead
			DataPart = Request.BinaryRead(PartSize)
			BytesRead = BytesRead + PartSize

			DoteyUpload_SourceData.Write DataPart

			Progress.UploadedBytes = BytesRead
			Progress.LastActivity = Now()

			' §ó·s¶i«×«H®§
			UpdateProgressInfo progressID

		Loop

		' ¤W¶Ç…C§ô¦Z§ó·s¶i«×«H®§
		Progress.ReadyState = "loaded" '¤W¶Ç…C§ô
		UpdateProgressInfo progressID

		Dim Binary
		DoteyUpload_SourceData.Position = 0
		Binary = DoteyUpload_SourceData.Read

		Dim BoundaryStart, BoundaryEnd, PosEndOfHeader, IsBoundaryEnd
		Dim Header, bFieldContent
		Dim FieldName
		Dim File
		Dim TwoCharsAfterEndBoundary

		BoundaryStart = InStrB(Binary, Boundary)
		BoundaryEnd = InStrB(BoundaryStart + LenB(Boundary), Binary, Boundary, 0)

		Do While (BoundaryStart > 0 And BoundaryEnd > 0 And Not IsBoundaryEnd)
			' Àò¨úªí³æÀYªºµ²§ô¦ì¸m
			PosEndOfHeader = InStrB(BoundaryStart + LenB(Boundary), Binary, StringToBinary(vbCrLf + vbCrLf))
						
			' ¤ÀÂ÷ªí³æÀY«H®§,Ãþ¦ü©ó¡G
			' Content-Disposition: form-data; name="file1"; filename="G:\homepage.txt"
			' Content-Type: text/plain
			Header = BinaryToString(MidB(Binary, BoundaryStart + LenB(Boundary) + 2, PosEndOfHeader - BoundaryStart - LenB(Boundary) - 2))

			' ¤ÀÂ÷ªí³æ¤º®e
			bFieldContent = MidB(Binary, (PosEndOfHeader + 4), BoundaryEnd - (PosEndOfHeader + 4) - 2)
			
			FieldName = GetFieldName(Header)
			' ¦pªG¬Oªþ¥ó
			If InStr (Header,"filename=""") > 0 Then
				Set File = New FileInfo
				
				' Àò¨ú¤å¥ó¬ÛÃö«H®§
				Dim clientPath
				clientPath = GetFileName(Header)
				File.FileName = GetFileNameByPath(clientPath)
				File.FileExt = GetFileExt(clientPath)
				File.FilePath = clientPath
				File.FileType = GetFileType(Header)
				File.FileStart = PosEndOfHeader + 3
				File.FileSize = BoundaryEnd - (PosEndOfHeader + 4) - 2
				File.FormName = FieldName

				' ¦pªG¸Ó¤å¥ó¤£¬°ªÅ¨Ã¤£¦s¦b¸Óªí³æ¶µ«O¦s¤§
				If Not Files.Exists(FieldName) And File.FileSize > 0 Then
					Files.Add FieldName, File
				End If
			'ªí³æ¼Æ¾Ú				
			Else
				' ¤¹³\¦P¦Wªí³æ
				If Form.Exists(FieldName) Then
					Form(FieldName) = Form(FieldName) & "," & BinaryToString(bFieldContent)
				Else
					Form.Add FieldName, BinaryToString(bFieldContent)
				End If
			End If

			' ¬O§_…C§ô¦ì¸m
			TwoCharsAfterEndBoundary = BinaryToString(MidB(Binary, BoundaryEnd + LenB(Boundary), 2))
			IsBoundaryEnd = TwoCharsAfterEndBoundary = "--"

			If Not IsBoundaryEnd Then ' ¦pªG¤£¬O…C§À, Ä~ÄòÅª¨ú¤U¤@¶ô
				BoundaryStart = BoundaryEnd
				BoundaryEnd = InStrB(BoundaryStart + LenB(Boundary), Binary, Boundary)
			End If
		Loop
		
		' ¸ÑªR¤å¥ó…C§ô«á§ó·s¶i«×«H®§
		Progress.UploadedBytes = TotalBytes
		Progress.ReadyState = "interactive" '¸ÑªR¤å¥ó…C§ô
		UpdateProgressInfo progressID

	End Sub

	'²§±`°T®§
	Private Sub Raise(Message)
		ErrMsg = ErrMsg & "[" & Now & "]" & Message & "<BR>"
		
		Progress.ErrorMessage = Message
		UpdateProgressInfo ProgressID
		
		'call Err.Raise(vbObjectError, "DoteyUpload", Message)

	End Sub

	' ¨úÃä¬É­È
	Private Function GetBoundary()
		Dim ContentType, ctArray, bArray
		ContentType = Request.ServerVariables("HTTP_CONTENT_TYPE")
		ctArray = Split(ContentType, ";")
		If Trim(ctArray(0)) = "multipart/form-data" Then
			bArray = Split(Trim(ctArray(1)), "=")
			GetBoundary = "--" & Trim(bArray(1))
		Else	'¦pªGform¤¤•Ê¦³¥]¬Amultipart/form-data¤W¶Ç¬OµL®Äªº
			GetBoundary = null
			Raise("¦pªGform¤¤•Ê¦³¥]¬Amultipart/form-data¤W¶Ç¬OµL®Äªº")
		End If
	End Function

	' ±N¤G¶i¨îÂà¤Æ¦¨¤å¥»
	Private Function BinaryToString(xBinary)
		Dim Binary
		if vartype(xBinary) = 8 then Binary = MultiByteToBinary(xBinary) else Binary = xBinary
		
	  Dim RS, LBinary
	  Const adLongVarChar = 201
	  Set RS = CreateObject("ADODB.Recordset")
	  LBinary = LenB(Binary)
		
		if LBinary>0 then
			RS.Fields.Append "mBinary", adLongVarChar, LBinary
			RS.Open
			RS.AddNew
				RS("mBinary").AppendChunk Binary 
			RS.Update
			BinaryToString = RS("mBinary")
		Else
			BinaryToString = ""
		End If
	End Function


	Function MultiByteToBinary(MultiByte)
	  Dim RS, LMultiByte, Binary
	  Const adLongVarBinary = 205
	  Set RS = CreateObject("ADODB.Recordset")
	  LMultiByte = LenB(MultiByte)
		if LMultiByte>0 then
			RS.Fields.Append "mBinary", adLongVarBinary, LMultiByte
			RS.Open
			RS.AddNew
				RS("mBinary").AppendChunk MultiByte & ChrB(0)
			RS.Update
			Binary = RS("mBinary").GetChunk(LMultiByte)
		End If
	  MultiByteToBinary = Binary
	End Function


	' ¦r¦ê²Å¨ì¤G¶i¨î
	Function StringToBinary(String)
		Dim I, B
		For I=1 to len(String)
			B = B & ChrB(Asc(Mid(String,I,1)))
		Next
		StringToBinary = B
	End Function

	'ªð¦^ªí³æ¦W
	Private Function GetFieldName(infoStr)
		Dim sPos, EndPos
		sPos = InStr(infoStr, "name=")
		EndPos = InStr(sPos + 6, infoStr, Chr(34) & ";")
		If EndPos = 0 Then
			EndPos = inStr(sPos + 6, infoStr, Chr(34))
		End If
		GetFieldName = Mid(infoStr, sPos + 6, endPos - _
			(sPos + 6))
	End Function

	'ªð¦^¤å¥ó¦W
	Private Function GetFileName(infoStr)
		Dim sPos, EndPos
		sPos = InStr(infoStr, "filename=")
		EndPos = InStr(infoStr, Chr(34) & CrLf)
		GetFileName = Mid(infoStr, sPos + 10, EndPos - _
			(sPos + 10))
	End Function

	'ªð¦^¤å¥óªº MIME type
	Private Function GetFileType(infoStr)
		sPos = InStr(infoStr, "Content-Type: ")
		GetFileType = Mid(infoStr, sPos + 14)
	End Function

	'®Ú¾Ú¸ô®|Àò¨ú¤å¥ó¦W
	Private Function GetFileNameByPath(FullPath)
		Dim pos
		pos = 0
		FullPath = Replace(FullPath, "/", "\")
		pos = InStrRev(FullPath, "\") + 1
		If (pos > 0) Then
			GetFileNameByPath = Mid(FullPath, pos)
		Else
			GetFileNameByPath = FullPath
		End If
	End Function

	'®Ú¾Ú¸ô®|Àò¨úÂX®i¦W
	Private Function GetFileExt(FullPath)
		Dim pos
		pos = InStrRev(FullPath,".")
		if pos>0 then GetFileExt = Mid(FullPath, Pos)
	End Function

	' §ó·s¶i«×«H®§
	' ¶i«×«H®§«O¦s¦bApplication¤¤ªºADODB.Recordset¹ï¶H¤¤
	Private Sub UpdateProgressInfo(progressID)
		Const adTypeText = 2, adDate = 7, adUnsignedInt = 19, adVarChar = 200
		
		If (progressID <> "" And IsNumeric(progressID)) Then
			Application.Lock()
			if IsEmpty(Application(UploadProgressInfo)) Then
				Set Info = Server.CreateObject("ADODB.Recordset")
				Set Application(UploadProgressInfo) = Info
				Info.Fields.Append "ProgressID", adUnsignedInt
				Info.Fields.Append "StartTime", adDate
				Info.Fields.Append "LastActivity", adDate
				Info.Fields.Append "TotalBytes", adUnsignedInt
				Info.Fields.Append "UploadedBytes", adUnsignedInt
				Info.Fields.Append "ReadyState", adVarChar, 128
				Info.Fields.Append "ErrorMessage", adVarChar, 4000
				Info.Open 
		 		Info("ProgressID").Properties("Optimize") = true
				Info.AddNew 
			Else
				Set Info = Application(UploadProgressInfo)
				If Not Info.Eof Then
					Info.MoveFirst()
					Info.Find "ProgressID = " & progressID
				End If
				If (Info.EOF) Then
					Info.AddNew
				End If
			End If

			Info("ProgressID") = clng(progressID)
			Info("StartTime") = Progress.StartTime
			Info("LastActivity") = Now()
			Info("TotalBytes") = Progress.TotalBytes
			Info("UploadedBytes") = Progress.UploadedBytes
			Info("ReadyState") = Progress.ReadyState
			Info("ErrorMessage") = Progress.ErrorMessage
			Info.Update

			Application.UnLock
		End IF
	End Sub

	' ®Ú¾Ú¤W¶ÇIDÀò¨ú¶i«×«H®§
	Public Function GetProgressInfo(progressID)

		Dim pi, Infos
		Set pi = New ProgressInfo
		If Not IsEmpty(Application(UploadProgressInfo)) Then
			Set Infos = Application(UploadProgressInfo)
			If Not Infos.Eof Then
				Infos.MoveFirst
				Infos.Find "ProgressID = " & progressID
				If Not Infos.EOF Then
					pi.StartTime = Infos("StartTime")
					pi.LastActivity = Infos("LastActivity")
					pi.TotalBytes = clng(Infos("TotalBytes"))
					pi.UploadedBytes = clng(Infos("UploadedBytes"))
					pi.ReadyState = Trim(Infos("ReadyState"))
					pi.ErrorMessage = Trim(Infos("ErrorMessage"))
					Set GetProgressInfo = pi
				End If
			End If
		End If
		Set GetProgressInfo = pi
	End Function

	' ²¾°£«ü©wªº¶i«×«H®§
	Private Sub RemoveProgressInfo(progressID)
		If Not IsEmpty(Application(UploadProgressInfo)) Then
			Application.Lock
			Set Info = Application(UploadProgressInfo)
			If Not Info.Eof Then
				Info.MoveFirst
				Info.Find "ProgressID = " & progressID
				If  Not Info.EOF Then
					Info.Delete
				End If
			End If

			' ¦pªG¨S¦³°O¿ý¤F, ª½±µÄÀ©ñ, Á×§K'800a0bcd'¿ù»~
			If Info.RecordCount = 0 Then
				Info.Close
				Application.Contents.Remove UploadProgressInfo
			End If
			Application.UnLock
		End If
	End Sub

	' ²¾°£«ü©wªº¶i«×«H®§
	Private Sub RemoveOldProgressInfo(progressID)
		If Not IsEmpty(Application(UploadProgressInfo)) Then
			Dim L
			Application.Lock

			Set Info = Application(UploadProgressInfo)
			Info.MoveFirst

			Do
				L = Info("LastActivity").Value
				If IsEmpty(L) Then
					Info.Delete() 
				ElseIf DateDiff("d", Now(), L) > 30 Then
					Info.Delete()
				End If
				Info.MoveNext()
			Loop Until Info.EOF

			' ¦pªG¨S¦³°O¿ý¤F, ª½±µÄÀ©ñ, Á×§K'800a0bcd'¿ù»~
			If Info.RecordCount = 0 Then
				Info.Close
				Application.Contents.Remove UploadProgressInfo
			End If
			Application.UnLock
		End If
	End Sub

End Class

'---------------------------------------------------
' ¶i«×«H®§ Ãþ
'---------------------------------------------------
Class ProgressInfo
	
	Public UploadedBytes
	Public TotalBytes
	Public StartTime
	Public LastActivity
	Public ReadyState
	Public ErrorMessage

	Private Sub Class_Initialize()
		UploadedBytes = 0	' ¤w¤W¶Ç¤j¤p
		TotalBytes = 0	' Á`¤j¤p
		StartTime = Now()	' ¶}©l®É¶¡
		LastActivity = Now()	 ' ³Ì«á§ó·s®É¶¡
		ReadyState = "uninitialized"	' uninitialized,loading,loaded,interactive,complete
		ErrorMessage = ""
	End Sub

	' Á`¤j¤p
	Public Property Get TotalSize
		TotalSize = FormatNumber(TotalBytes / 1024, 0, 0, 0, -1) & " K"
	End Property 

	' ¤w¤W¶Ç¤j¤p
	Public Property Get SizeCompleted
		SizeCompleted = FormatNumber(UploadedBytes / 1024, 0, 0, 0, -1) & " K"
	End Property 

	' ¤w¤W¶Ç¬í¼Æ
	Public Property Get ElapsedSeconds
		ElapsedSeconds = DateDiff("s", StartTime, Now())
	End Property 

	' ¤w¤W¶Ç®É¶¡
	Public Property Get ElapsedTime
		If ElapsedSeconds > 3600 then
			ElapsedTime = ElapsedSeconds \ 3600 & " ®É " & (ElapsedSeconds mod 3600) \ 60 & " ¤À " & ElapsedSeconds mod 60 & " ¬í"
		ElseIf ElapsedSeconds > 60 then
			ElapsedTime = ElapsedSeconds \ 60 & " ¤À " & ElapsedSeconds mod 60 & " ¬í"
		else
			ElapsedTime = ElapsedSeconds mod 60 & " ¬í"
		End If
	End Property 

	' ¶Ç¿é³t²v
	Public Property Get TransferRate
		If ElapsedSeconds > 0 Then
			TransferRate = FormatNumber(UploadedBytes / 1024 / ElapsedSeconds, 2, 0, 0, -1) & " K/¬í"
		Else
			TransferRate = "0 K/¬í"
		End If
	End Property 

	' §¹¦¨¦Ê¤À¤ñ
	Public Property Get Percentage
		If TotalBytes > 0 Then
			Percentage = fix(UploadedBytes / TotalBytes * 100) & "%"
		Else
			Percentage = "0%"
		End If
	End Property 

	' ¦ô­p³Ñ¾l®É¶¡
	Public Property Get TimeLeft
		If UploadedBytes > 0 Then
			SecondsLeft = fix(ElapsedSeconds * (TotalBytes / UploadedBytes - 1))
			If SecondsLeft > 3600 then
				TimeLeft = SecondsLeft \ 3600 & " ®É " & (SecondsLeft mod 3600) \ 60 & " ¤À " & SecondsLeft mod 60 & " ¬í"
			ElseIf SecondsLeft > 60 then
				TimeLeft = SecondsLeft \ 60 & " ¤À " & SecondsLeft mod 60 & " ¬í"
			else
				TimeLeft = SecondsLeft mod 60 & " ¬í"
			End If
		Else
			TimeLeft = "¥¼ª¾"
		End If
	End Property 

End Class

'---------------------------------------------------
' ¤å¥ó«H®§ Ãþ
'---------------------------------------------------
Class FileInfo
	
	Dim FormName, FileName, FilePath, FileSize, FileType, FileStart, FileExt, NewFileName

	Private Sub Class_Initialize 
		FileName = ""		' ¤å¥ó¦W
		FilePath = ""			' ClientºÝ¸ô®|
		FileSize = 0			' ¤å¥ó¤j¤p
		FileStart= 0			' ¤å¥ó¶}©l¦ì¸m
		FormName = ""	'ªí³æ¦W
		FileType = ""		' ¤å¥óContent Type
		FileExt = ""			'¤å¥óÂX®i¦W
		NewFileName = ""	'¤W¶Ç«á¤å¥ó¦WºÙ
	End Sub

	Public Function Save()
		SaveAs(FileName)
	End Function

	'«O¦s¤å¥ó
	Public Function SaveAs(fullpath)
		Dim dr
		SaveAs = false
		If trim(fullpath) = "" Or FileStart = 0 Or FileName = "" Or right(fullpath,1) = "/" Then Exit Function
		
		NewFileName = GetFileNameByPath(fullpath)

		Set dr = CreateObject("Adodb.Stream")
		dr.Mode = 3
		dr.Type = 1
		dr.Open
		DoteyUpload_SourceData.position = FileStart
		DoteyUpload_SourceData.copyto dr, FileSize
		dr.SaveToFile MapPath(FullPath), 2
		dr.Close
		set dr = nothing 
		SaveAs = true
	End function

	'¨ú±oServerºÝ¸ô®|
	Private Function MapPath(Path)
		If InStr(1, Path, ":") > 0 Or Left(Path, 2) = "\\" Then
			MapPath = Path 
		Else 
			MapPath = Server.MapPath(Path)
		End If
	End function

	'®Ú¾Ú¸ô®|Àò¨ú¤å¥ó¦WºÙ
	Private Function GetFileNameByPath(FullPath)
		Dim pos
		pos = 0
		FullPath = Replace(FullPath, "/", "\")
		pos = InStrRev(FullPath, "\") + 1
		If (pos > 0) Then
			GetFileNameByPath = Mid(FullPath, pos)
		Else
			GetFileNameByPath = FullPath
		End If
	End Function

End Class

%>
