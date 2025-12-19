<%Response.Charset = "big5"%>
<!--#include File="inc/Common.asp"-->
<!--#include File="inc/Func.asp"-->
<!--#include file="inc/ASP_upload.asp"-->
<%
on error resume next
Server.ScriptTimeout = 900


Set upload= New DoteyUpload

		
formPath = "upload/"
filepath = replace(formPath,"/","\")
savetopath = formPath

'response.write formPath  & "<br>" & formPath 

Upload.Upload() '上傳文件

' 取得所有已上傳文件

'Response.write "1:" &  Err.Description

Randomize '初始化隨機數生成器

If upload.ErrMsg = "" then

	For each formName in upload.Form 
			ActionURL=upload.Form("actionurl")
	Next
	
						
	For Each fileItem In Upload.Files.Items
		
			'response.write fileItem.FileName & "," & fileItem.FileExt & "<br>"
			FieldName=fileItem.FormName '取得欄位名稱
			Ext = lcase(right(fileItem.FileExt,len(fileItem.FileExt)-1)) '取得副檔名
			FileSize = round(fileItem.FileSize/1024) '取得檔案大小 K
			
			theFileName = Rdn12()&fileItem.FileName '重新命名檔案

			SavePathUrl = savetopath  			
			Set fs = Server.Createobject("scripting.filesystemobject")
			
			
			IF Ext="csv" Then
			
			'------------------------------------------------------------------------------
			' 判斷目錄是否已存在 
			'------------------------------------------------------------------------------	
							
			if not fs.FolderExists(Server.MapPath(savetopath )) Then
				fs.CreateFolder(Server.MapPath(savetopath ))
			end if
			if not fs.FolderExists(Server.MapPath(SavePathUrl )) Then
				fs.CreateFolder(Server.MapPath(SavePathUrl ))
			end if
		

			 '------------------------------------------------------------------------------
		   ' 判斷檔案是否已存在 by Mark
		   '------------------------------------------------------------------------------
			if fs.fileexists(Server.MapPath(SavePathUrl & theFileName )) then
				fs.Deletefile Server.MapPath(SavePathUrl & theFileName )
			end if
			
			finalfilename = SavePathUrl & theFileName
			
		   '------------------------------------------------------------------------------
		   'response.write Err.description & "[" & Server.MapPath(finalfilename)  & "]"
		   
	
			if fs.fileexists(Server.MapPath(SavePathUrl)) then
				'response.write Server.MapPath(SavePathUrl)
				fs.Deletefile Server.MapPath(SavePathUrl)
			end if
			
			Set fs = nothing

			fileItem.SaveAs finalfilename
			
			
			ELSE
				call ErrorBack("上傳檔案副檔名錯誤，請確認副檔名是否為*.CSV。")
			End IF
			
															
		Next
		
Else
	Response.Write("上傳過程中出現錯誤:<br>" & Upload.ErrMsg)
End If



response.redirect "index.asp?p="&ActionURL&"&filename="&Server.URLEncode(theFileName)


%>
<!--#Include File="inc/Close_Connection.asp"-->