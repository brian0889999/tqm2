//§PÂ_Äæ¦ì­È¦b¸ê®Æ®w¬O§_¦s¦b¶··f°tJquery.js
function ChecktheSame(obj,tbnm,tbcou,desc){
	var checkstr = obj.value;
	$.ajax({
		url: "inc/checktheSame.asp",
		type: "GET",
		data: "tbnm="+tbnm+"&tbcou="+tbcou+"&str="+checkstr,
		error: function() { alert("error") },
		success: function(msg){
			if(msg=="0")
			{}
			else
			{
			alert("¡i"+desc+"¡j¤w¸g­«½Æ¡A½Ð­«·s¿é¤J!!");
			obj.value="";
			}
		}
	});

}





//²£¥Íyy combo
function combo_yy(ctrlname,i_year){
	var tempstr = "";
	var selectstr = "";
	var curdate = new Date()
	var x = curdate.getYear()
	//x=x-1911;
	tempstr = '<SELECT Name="'+ctrlname+'" class="style1"><option value="">½Ð¿ï¾Ü</option>';
	
	
	for(i=x-80;i<x+1;i++)
	{
		if(i_year==null||i_year=="")
		{
		}
		else
		{
			if(i==i_year)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		tempstr=tempstr+'<Option class="style1" value="'+i+'" '+selectstr+'>'+i+'</Option>';
	}
	tempstr = tempstr + '</SELECT>';
	return tempstr;
}
//²£¥Ímm combo
function combo_mm(ctrlname,i_month){
	var tempstr = "";
	var selectstr = "";
	var curdate = new Date();
	var x = curdate.getMonth()+1;
	tempstr = '<SELECT Name="'+ctrlname+'" class="style1"><option value="">½Ð¿ï¾Ü</option>';
	for(i=1;i<13;i++)
	{
		if(i_month==null||i_month=="")
		{
		}
		else
		{
			if(i==i_month)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		
		
		if(i<10)
		{
			showstr = "0"+i.toString();	
		}
		else
		{
			showstr = i;
		}

		tempstr=tempstr+'<Option class="style1" value="'+showstr+'" '+selectstr+'>'+showstr+'</Option>';

	}
	tempstr = tempstr + '</SELECT>';
	return tempstr;
}
//²£¥Ídd combo
function combo_dd(ctrlname,i_day){
	var tempstr = "";
	var selectstr = "";
	curdate = new Date();
	var x = curdate.getDate();
	tempstr = '<SELECT Name="'+ctrlname+'" class="style1"><option value="">½Ð¿ï¾Ü</option>';
	for(i=1;i<32;i++)
	{
		if(i_day==null||i_day=="")
		{
		}
		else
		{
			if(i==i_day)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		
		if(i<10)
		{
			showstr = "0"+i.toString();	
		}
		else
		{
			showstr = i;
		}

		tempstr=tempstr+'<Option class="style1" value="'+showstr+'" '+selectstr+'>'+showstr+'</Option>';
	}
	tempstr = tempstr + '</SELECT>';
	return tempstr;
}

//²£¥Íhh combo
function combo_hh(ctrlname,i_hour){
	var tempstr = "";
	var selectstr = "";
	curdate = new Date();
	var x = curdate.getHours();
	tempstr = '<SELECT Name="'+ctrlname+'" class="style1">';
	for(i=0;i<24;i++)
	{
		if(i_hour==null||i_hour=="")
		{
			if(i==x)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		else
		{
			if(i==i_hour)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		
		if(i<10)
		{
			showstr = "0"+i.toString();	
		}
		else
		{
			showstr = i;
		}

		tempstr=tempstr+'<Option class="style1" value="'+showstr+'" '+selectstr+'>'+showstr+'</Option>';

	}
	tempstr = tempstr + '</SELECT>';
	return tempstr;
}


//²£¥Íminute combo
function combo_nn(ctrlname,i_minute){
	var tempstr = "";
	var selectstr = "";
	curdate = new Date();
	var x = curdate.getMinutes();
	tempstr = '<SELECT Name="'+ctrlname+'" class="style1">';
	for(i=0;i<60;i++)
	{
		if(i_minute==null||i_minute=="")
		{
			if(i==x)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		else
		{
			if(i==i_minute)
			{selectstr = " selected ";}
			else
			{selectstr = "";}
		}
		
		if(i<10)
		{
			showstr = "0"+i.toString();	
		}
		else
		{
			showstr = i;
		}

		tempstr=tempstr+'<Option class="style1" value="'+showstr+'" '+selectstr+'>'+showstr+'</Option>';
		
	}
	tempstr = tempstr + '</SELECT>';
	return tempstr;
}

//function Name¡GisId
//Desc¡GÀË¬dID&PW¬O§_§t¦³«Dªk¦r¤¸
//str ¡G­nÀË¬dªº¦r¦ê
//return¡Gflase¡G§t¦³ true¡G¥¿½T
function isId(str)
{
  var strSource ="0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ";
  var ch;
  var i;
  var temp;
  if(str!="")
  {
	  for (i=0;i<=(str.length-1);i++)
	  {
	 
		ch = str.charAt(i);
		temp = strSource.indexOf(ch);
		if (temp==-1)
		{
		 return false;
		}
	  }
	  if (strSource.indexOf(ch)==-1)
	  {
		return false;
	  }
	  else
	  {
		return true;
	  }
  }
  else
  {
	  return true;
  }
}

//¨ç‡Û¦W¡GisEmail
//¥\¯à¤¶„j¡GJ…Vƒ¤­±‰r¤Jªº­È¬O§_ƒoemail®æ¦¡ªº.
//ƒò‡Û: ƒò‡Ûƒo‰r¤Jªº¦r²Å¦ê
function isEmail(string)
{
   if (string.search(/^\w+((-\w+)|(\.\w+))*\@[A-Za-z0-9]+((\.|-)[A-Za-z0-9]+)*\.[A-Za-z0-9]+$/) != -1)
   {
    return true;
   }
   else
   {
    return false;
   }
}

//¨ç‡Û¦W¡Ground
//¥\¯à¤¶„j¡G¥|ªÙ¤­¤Jªº¨ç‡Û.
//ƒò‡Û: Vƒo¨ú¨ìªº‡Û¦r,Pƒo¤p‡ÛŠ»¦Z­±ªº¦ì‡Û.
function round(v,p){
         var tempInt,tempDot,temp,Power,xxrl
   temp = v;
   Power = 1;
   for(var i=0;i<p;i++){
      Power = Power * 10;
   }
   tempInt=parseInt(temp*Power);
   tempDot=v*Power-tempInt;
   if(tempDot>=0.499){
    tempInt=tempInt+1;
   }
   xxrl = parseFloat(tempInt/Power,4);
}

function trim(str)
{     
	while (str.charAt(0)==" ")
          {str=str.substr(1);}     
    while (str.charAt(str.length-1)==" ")
         {str=str.substr(0,str.length-1);}
     return(str);
}


function OpenWinXYnew(theURL,FormName,CtrlName,features,n,m)
{
   var Name=FormName+"EINSTAND"+CtrlName;
   var x = event.clientX+parseInt(n);
   var y = event.clientY+parseInt(m);
   var loca = "left="+x+",top="+y;
   if (features==""){features=loca;}else{features=features+","+loca;}
   var remote=open(theURL,Name,features);
   remote.opener=self;
}




//calendar js
var Parent_URL_Glb=null;	// ³o­ÓÅÜ¼Æ¤£¯à´«¦W¦r,§_«h ToDailyCalendar.asp ¤£·|§@¥Î

function CalendarWindow()
{
  //Do Nothing
}
function OpenCalendarWin(theURL,FormName,CtrlName,features)
{
   var theCtrl=eval("document."+FormName+"."+CtrlName);
   if (theCtrl!=null)
   {
      theURL+="?SelectedDate="+theCtrl.value;
   }
   var Name=FormName+"EINSTAND"+CtrlName;
   features+=" left="+window.event.screenX+" top="+window.event.screenY;
   var remote=open(theURL,Name,features);
   remote.opener=self;
}

function OpenCalendarWin3(theURL,FormName,CtrlName,features,n)
{
   var theCtrl=eval("document."+FormName+"."+CtrlName);
   if (theCtrl!=null)
   {
      theURL+="?SelectedDate="+theCtrl.value+"&Flag="+n;
   }
   var Name=FormName+"EINSTAND"+CtrlName;
   features+=" left="+window.event.screenX+" top="+window.event.screenY;
   var remote=open(theURL,Name,features);
   remote.opener=self;
}

function OpenCalendarWin2(theURL,FormName,YCtrl,MCtrl,DCtrl,features)
{
   var theYCtrl=eval("document."+FormName+"."+YCtrl);
   var theMCtrl=eval("document."+FormName+"."+MCtrl);
   var theDCtrl=eval("document."+FormName+"."+DCtrl);
   if ((theYCtrl!=null)&&(theMCtrl!=null)&&(theDCtrl!=null))
   {
      theURL+="?SelectedDate="+theYCtrl.value+"/"+theMCtrl.value+"/"+theDCtrl.value;
   }
   var Name=FormName+"EINSTAND"+YCtrl+"EINSTAND"+MCtrl+"EINSTAND"+DCtrl;
   features+=" left="+window.event.screenX+" top="+window.event.screenY;
   var remote=open(theURL,Name,features);
   remote.opener=self;
}

function OpenCalendarDaily(theURL,nWidth,nHeight,ParentURL)
{
   var features="width="+nWidth+",height="+nHeight;
   if (document.all) // IE
   {
      var nBorder=8;
      var x=window.event.screenX;
      var y=window.event.screenY;
      if ((x+nWidth+nBorder)>screen.width)   x=screen.width-nWidth-nBorder;
      if ((y+nHeight+nBorder)>screen.height) y=screen.height-nHeight-nBorder;
      features="left="+x+",top="+y+",width="+nWidth+",height="+nHeight;
   }
   var remote=open(theURL,"",features);
   if (remote!=null) 
   {
      remote.opener=self;
	  Parent_URL_Glb=ParentURL;
   }
}

function doback(str,itemname)
{
	var retrunstr="";
	itemArray = str.split("#@#");
	for(i=0;i<itemArray.length;i++){
		items = itemArray[i].split("#:#");
		if(items[0]==itemname)
		{
			retrunstr=items[1];
			break;
		}
		//alert(items[0]+","+items[1]);
	}
	return retrunstr;
}
