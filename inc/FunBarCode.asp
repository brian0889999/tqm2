<%
'On Error Resume Next
Dim FnBarcode(106)
FnBarcode(0)="||_||__||__"	'Space or O / u
FnBarcode(1)="||__||_||__"	'!
FnBarcode(2)="||__||__||_"	'"
FnBarcode(3)="|__|__||___"	'#
FnBarcode(4)="|__|___||__"	'$
FnBarcode(5)="|___|__||__"	'%
FnBarcode(6)="|__||__|___"	'&
FnBarcode(7)="|__||___|__"	''
FnBarcode(8)="|___||__|__"	'(
FnBarcode(9)="||__|__|___"	')
FnBarcode(10)="||__|___|__"	'*
FnBarcode(11)="||___|__|__"	'+
FnBarcode(12)="|_||__|||__"	',
FnBarcode(13)="|__||_|||__"	'-
FnBarcode(14)="|__||__|||_"	'.
FnBarcode(15)="|_|||__||__"	'/
FnBarcode(16)="|__|||_||__"	'0
FnBarcode(17)="|__|||__||_"	'1
FnBarcode(18)="||__|||__|_"	'2
FnBarcode(19)="||__|_|||__"	'3
FnBarcode(20)="||__|__|||_"	'4
FnBarcode(21)="||_|||__|__"	'5
FnBarcode(22)="||__|||_|__"	'6
FnBarcode(23)="|||_||_|||_"	'7
FnBarcode(24)="|||_|__||__"	'8
FnBarcode(25)="|||__|_||__"	'9
FnBarcode(26)="|||__|__||_"	':
FnBarcode(27)="|||_||__|__"	';
FnBarcode(28)="|||__||_|__"	'<
FnBarcode(29)="|||__||__|_"	'=
FnBarcode(30)="||_||_||___"	'>
FnBarcode(31)="||_||___||_"	'?
FnBarcode(32)="||___||_||_"	'@
FnBarcode(33)="|_|___||___"	'A
FnBarcode(34)="|___|_||___"	'B
FnBarcode(35)="|___|___||_"	'C
FnBarcode(36)="|_||___|___"	'D	
FnBarcode(37)="|___||_|___"	'E
FnBarcode(38)="|___||___|_"	'F
FnBarcode(39)="||_|___|___"	'G
FnBarcode(40)="||___|_|___"	'H
FnBarcode(41)="||___|___|_"	'I
FnBarcode(42)="|_||_|||___"	'J
FnBarcode(43)="|_||___|||_"	'K
FnBarcode(44)="|___||_|||_"	'L
FnBarcode(45)="|_|||_||___"	'M
FnBarcode(46)="|_|||___||_"	'N
FnBarcode(47)="|___|||_||_"	'O
FnBarcode(48)="|||_|||_||_"	'P
FnBarcode(49)="||_|___|||_"	'Q
FnBarcode(50)="||___|_|||_"	'R
FnBarcode(51)="||_|||_|___"	'S
FnBarcode(52)="||_|||___|_"	'T
FnBarcode(53)="||_|||_|||_"	'U
FnBarcode(54)="|||_|_||___"	'V
FnBarcode(55)="|||_|___||_"	'W
FnBarcode(56)="|||___|_||_"	'X
FnBarcode(57)="|||_||_|___"	'Y
FnBarcode(58)="|||_||___|_"	'Z
FnBarcode(59)="|||___||_|_"	'[
FnBarcode(60)="|||_||||_|_"	'\
FnBarcode(61)="||__|____|_"	']
FnBarcode(62)="||||___|_|_"	'^
FnBarcode(63)="|_|__||____"	'_
FnBarcode(64)="|_|____||__"	'`
FnBarcode(65)="|__|_||____"	'a
FnBarcode(66)="|__|____||_"	'b
FnBarcode(67)="|____|_||__"	'c
FnBarcode(68)="|____|__||_"	'd
FnBarcode(69)="|_||__|____"	'e
FnBarcode(70)="|_||____|__"	'f
FnBarcode(71)="|__||_|____"	'g
FnBarcode(72)="|__||____|_"	'h
FnBarcode(73)="|____||_|__"	'i
FnBarcode(74)="|____||__|_"	'j
FnBarcode(75)="||____|__|_"	'k
FnBarcode(76)="||__|_|____"	'l
FnBarcode(77)="||||_|||_|_"	'm
FnBarcode(78)="||____|_|__"	'n
FnBarcode(79)="|___||||_|_"	'o
FnBarcode(80)="|_|__||||__"	'p
FnBarcode(81)="|__|_||||__"	'q
FnBarcode(82)="|__|__||||_"	'r
FnBarcode(83)="|_||||__|__"	's
FnBarcode(84)="|__||||_|__"	't
FnBarcode(85)="|__||||__|_"	'u
FnBarcode(86)="||||_|__|__"	'v
FnBarcode(87)="||||__|_|__"	'w
FnBarcode(88)="||||__|__|_"	'x
FnBarcode(89)="||_||_||||_"	'y
FnBarcode(90)="||_||||_||_"	'z
FnBarcode(91)="||||_||_||_" 	'{
FnBarcode(92)="|_|_||||___"	'|
FnBarcode(93)="|_|___||||_"	'}
FnBarcode(94)="|___|_||||_"	'~
FnBarcode(95)="|_||||_|___"
FnBarcode(96)	="|_||||___|_"
FnBarcode(97)	="||||_|_|___"
FnBarcode(98)	="||||_|___|_"
FnBarcode(99)	="|_|||_||||_"	'Code C
FnBarcode(100)="|_||||_|||_"	'Code B
FnBarcode(101)="|||_|_||||_"	'Code A
FnBarcode(102)="||||_|_|||_" 	'FNC1
FnBarcode(103)="||_|____|__"	'Start Code A
FnBarcode(104)="||_|__|____"	'Start Code B
FnBarcode(105)="||_|__|||__"	'Start Code C
FnBarcode(106)="||___|||_|_||" 'Stop

function AsciiToCodeValue(AsciiNum)
	AsciiToCodeValue = AsciiNum - 32
end function

function CodeAsciiToCodeValue(fnthiscode,fndostr)
	select case fndostr
		case "[Start A]"
			CodeAsciiToCodeValue = 103
		case "[Start B]"
			CodeAsciiToCodeValue = 104		
		case "[Start C]"
			CodeAsciiToCodeValue = 105		
		case "[Code A]"
			CodeAsciiToCodeValue = 101		
		case "[Code B]"
			CodeAsciiToCodeValue = 100		
		case "[Code C]"
			CodeAsciiToCodeValue = 99	
		case else
			Select case fnthiscode
				case "C"
					CodeAsciiToCodeValue = cdbl(fndostr)
				case "B","A"
					CodeAsciiToCodeValue = cdbl(AsciiToCodeValue(asc(fndostr)))
			end select
	end select
end function


'02092X000001800

function fnCode128(fnstr)
	if len(fnstr)>=10 then
		'使用最佳演算法去中途轉碼
		'決定一開始使用code B or Code C
		ReDim fnCodeArray(0)
		ReDim fnStrArray(0)
		
		fnStartCode = 104 ' [Start B]	
		fnOnCode = "B"
		fnOnW = 1
		if IsNumeric(left(fnstr,4)) then
			fnStartCode = 105 ' [Start C]	
			fnOnCode = "C"
			fnOnW = 2
		end if
		fnCodeArray(0) = fnOnCode
		fnStrArray(0) = "[Start "&fnOnCode&"]"
		
		
		fnx = 1
		do while fnx <= len(fnstr)
			StrN = StrN + 1
			Redim preserve fnStrArray(StrN)
			Redim preserve fnCodeArray(StrN)
			fnCodeArray(StrN) = fnOnCode
			fnStrArray(StrN) = mid(fnstr,fnx,fnOnW)

			'更換定位點
			fnx = fnx + fnOnW
			
			if fnx<=len(fnstr) Then
				'判斷是否要中途轉碼
				select case fnOnCode
					case "B"
						'判斷剩餘字數
						if (len(fnstr) - fnx)+1 >= 6 then
							'後面有六個連續數字
							if IsNumeric(mid(fnstr,fnx,6)) Then
								fnOnCode = "C"
								fnOnW = 2
								StrN = StrN + 1
								Redim preserve fnStrArray(StrN)
								Redim preserve fnCodeArray(StrN)
								fnCodeArray(StrN) = fnOnCode
								fnStrArray(StrN) = "[Code "&fnOnCode&"]"
							end if
						end if
					case "C"
						'不為數字或少於2碼改成使用code B
						if Not IsNumeric(mid(fnstr,fnx,2)) or len(mid(fnstr,fnx,2))<2 then
								fnOnCode = "B"
								fnOnW = 1		
								StrN = StrN + 1
								Redim preserve fnStrArray(StrN)
								Redim preserve fnCodeArray(StrN)
								fnCodeArray(StrN) = fnOnCode
								fnStrArray(StrN) = "[Code "&fnOnCode&"]"												
						end if
				end select
			end if
			
		loop
		


		Redim fnCodeValueArray(Ubound(fnStrArray))
		sumValue = 0
		for x=0 to Ubound(fnStrArray)
			fnCodeValueArray(x) = CodeAsciiToCodeValue(fnCodeArray(x),fnStrArray(x))
			'response.write fnCodeArray(x)&","&fnStrArray(x)&","&fnCodeValueArray(x)&"<br>"
			if x=0 then
				sumValue = fnCodeValueArray(x)
			else
				sumValue = sumValue + x*fnCodeValueArray(x)
			end if
		Next
		Redim preserve fnCodeValueArray(UBound(fnCodeValueArray)+2)
		fnCodeValueArray(UBound(fnCodeValueArray)-1) = sumValue mod 103
		fnCodeValueArray(UBound(fnCodeValueArray)) = 106
		fnResult = ""
		for idx=0 to ubound(fnCodeValueArray)		
			'response.write fnCodeValueArray(idx) & "<br>"
			fnResult = fnResult & FnBarcode(fnCodeValueArray(idx))
		Next
		
		fnCode128 = drawBarcode(fnResult,1,30) 
	else
		'使用全部CodeB
		fnCode128 = fnCode128b(fnstr) 
	end if
	
end function


Function fnCode128b(fnstr)
	if fnstr&"">"" Then
		Redim fnGenStr( len(fnstr)+2 )
		fnGenStr(0) = 104 '[Start B]
		for fnx = 1 to len(fnstr)
			'CodeB支援ANCII 32-126
			asc_str = cdbl(asc(mid(fnstr,fnx,1)))
			if asc_str <32 or asc_str>126 then
				'超過範圍填空白
				asc_str = 32
			end if
			fnGenStr(fnx) =  AsciiToCodeValue(asc_str)
		next	
		sumValue = 0
		for idx=0 to ubound(fnGenStr)-2
			if idx=0 then
				sumValue = sumValue + fnGenStr(idx)
			end if
			sumValue = sumValue + idx*fnGenStr(idx)
		next
		fnGenStr(len(fnstr)+1) = sumValue mod 103
		fnGenStr(len(fnstr)+2) = 106 '[Stop]
		fnResult = ""
		for idx=0 to ubound(fnGenStr)		
			'response.write fnGenStr(idx) & "<br>"
			fnResult = fnResult & FnBarcode(fnGenStr(idx))
		Next
	end if
	'fnReBuildStr = finalstr
	fnCode128b = drawBarcode(fnResult,1,30) 
End Function

Function drawBarcode(fnbarcodestr,fnwidth,fnheight)
	dim code_H,code_W,fnc
	code_H=fnheight
	code_W=fnwidth
	fnc = fnbarcodestr
	'使用圖片
	fnc = replace(fnc,"_","<img border=""0"" src=""images/Code_W.gif"" height="""& code_H &""" width="""& code_W &""">") 
	fnc = replace(fnc,"|","<img border=""0"" src=""images/Code_B.gif"" height="""& code_H &""" width="""& code_W &""">") 
	'使用背景
	'fnc = replace(fnc,"_","<SPAN STYLE='BACKGROUND-COLOR:#FFFFFF;WIDTH:"&code_w&";HEIGHT:"&code_H&";'></SPAN>")
	'fnc = replace(fnc,"|","<SPAN STYLE='BACKGROUND-COLOR:#000000;WIDTH:"&code_w&";HEIGHT:"&code_H&";'></SPAN>")
	'計算寬度
	fnSpanWidth = len(fnbarcodestr)*code_W
	drawBarcode = "<span style=""width:"&fnSpanWidth&"px;display:inline-block;"">"&fnc&"</span>"
End Function




'調用
'response.write fnCode128("00102020801009000003")
'response.write "<br><br><br>"
'response.write fnCode128("02092X000001800")
'response.write "<br><br><br>"
'response.write fnCode128b("02092X000001800")




%>
