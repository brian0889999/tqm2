// JavaScript Document

function showMaterials(){
	$("#Case_Materials").html("<center><Img src='Images/ajax-loader.gif'></center>");
	$.ajax({
		url: "Materials_List.asp",
		dataType : "html",
		data: "case_no="+thisForm.CASE_NO.value,
		type: "POST",
		error: function() { alert("error") },
		success: function(msg){
			if(doback(msg,'ERROR')!="")
			{
				alert(doback(msg,'ERROR'));
			}
			else
			{
				$("#Case_Materials").html(msg);
			}
		}
	});
}



function Materials_Do(n){
	$("#Materials").html("<center><Img src='Images/ajax-loader.gif'></center>");
	$.ajax({
		url: "Materials.asp",
		dataType : "html",
		data: "case_no="+thisForm.CASE_NO.value+"&n="+n,
		type: "POST",
		error: function() { alert("error") },
		success: function(msg){
			if(doback(msg,'ERROR')!="")
			{
				alert(doback(msg,'ERROR'));
			}
			else
			{
				$("#Materials").html(msg);
			}
		}
	});
}

function DoGetbpart(){
	OpenWinXYnew('WIN_Bpart.asp','','','scrollbars=yes,width=500,height=300',-200,0);
}


function GetSmsHistory(case_no){
	OpenWinXYnew('WIN_Sms_History.asp?caseno='+case_no,'','','scrollbars=yes,width=500,height=300',0,0);
}


function DoGetInfo(){
	if(thisForm.company_id.value!=""&&thisForm.company_nm.value=="")
	{
		getInfo(thisForm.company_id.value);
	}
	else
	{
		OpenWinXYnew('WIN_Search_Company.asp','','','scrollbars=yes,width=500,height=300',0,0);
	}
}


function DoGetPersonInfo(){
	if(thisForm.person_id.value!="")
	{
		getPersonInfo(thisForm.person_id.value);
	}
	else
	{
		if(thisForm.company_id.value!=""){
			OpenWinXYnew('WIN_Search_Person.asp?actgr_id='+thisForm.actgr_id.value,'','','scrollbars=yes,width=500,height=300',0,0);
		}
		else
		{
			alert("請先填入支部ID!!");
		}
		
	}
	
}

function getPersonInfo(person_id){
	$.ajax({
		url: "inc/addCasePerson.asp",
		dataType : "html",
		data: "case_no="+thisForm.CASE_NO.value+"&case_no_temp=<%=Session("CaseNoTemp")%>"+"&person_id="+person_id,
		type: "POST",
		error: function() { alert("error") },
		success: function(msg){
			if(doback(msg,'ERROR')!="")
			{
				alert(doback(msg,'ERROR'));
				thisForm.person_id.value="";
			}
			else
			{
				thisForm.person_id.value="";
				showCasePerson();
			}
		}
	});
	
}

function showCasePerson(){
	$("#CasePersonList").html("<center><Img src='Images/ajax-loader.gif'></center>");
	$.ajax({
		url: "inc/showCasePerson.asp",
		dataType : "html",
		data: "case_no="+thisForm.CASE_NO.value+"&case_no_temp=<%=Session("CaseNoTemp")%>",
		type: "POST",
		error: function() { alert("error") },
		success: function(msg){
			$("#CasePersonList").html(msg);
		}
	});
}

function delCasePerson(uniq){
	$.ajax({
		url: "inc/delCasePerson.asp",
		dataType : "html",
		data: "uniq="+uniq+"&case_no="+thisForm.CASE_NO.value+"&case_no_temp=<%=Session("CaseNoTemp")%>",
		type: "POST",
		error: function() { alert("error") },
		success: function(msg){
			showCasePerson();
		}
	});
}



function DoGetItemInfo(){
	if(thisForm.item_id.value!=""&&thisForm.item_tagno.value=="")
	{
		getItemInfo(thisForm.item_id.value);
	}
	else
	{
		if(thisForm.company_id.value!=""){
			OpenWinXYnew('WIN_Search_Item.asp?company_id='+escape(thisForm.company_id.value),'','','scrollbars=yes,width=500,height=300',0,0);
		}
		else
		{
			alert("請先填入支部ID!!");
		}
		
	}
	
}


function getItemInfo(item_id){
	$.ajax({
		url: "inc/getItemInfo.asp",
		dataType : "html",
		data: "item_id="+escape(item_id)+"&company_id="+escape(thisForm.company_id.value)+"&nowdt="+escape(thisForm.case_dt.value+' '+thisForm.case_tm.value),
		type: "POST",
		error: function(){
		 	alert("error") 
			thisForm.item_id.value="";
			thisForm.item_tagno.value="";
			thisForm.item_system_id.value="";
			$("#item_group").html("<Select name='item_group_id' class='FormText' style='width:130px;'><Option value=''></Option></Select>");
			thisForm.z_udf_string_2.value="";
			thisForm.z_udf_string_2_hours.value="";
			thisForm.limited_dt.value="";
			},
		success: function(msg){
			if(doback(msg,'ERROR')!="")
			{
				alert(doback(msg,'ERROR'));
				thisForm.item_id.value="";
				thisForm.item_tagno.value="";
				thisForm.item_system_id.value="";
				$("#item_group").html("<Select name='item_group_id' class='FormText' style='width:130px;'><Option value=''></Option></Select>");
				thisForm.z_udf_string_2.value="";
				thisForm.z_udf_string_2_hours.value="";
				thisForm.limited_dt.value="";
			}
			else
			{
			thisForm.item_id.value = doback(msg,'item_id');
			thisForm.item_tagno.value= doback(msg,'tagno');
			thisForm.item_system_id.value = doback(msg,'item_system_id');
			//alert(doback(msg,'item_group'));
			$("#item_group").html(doback(msg,'item_group'));
			thisForm.z_udf_string_2.value = doback(msg,'z_udf_string_2');
			thisForm.z_udf_string_2_hours.value= doback(msg,'z_udf_string_2_hours');
			thisForm.limited_dt.value= doback(msg,'limited_dt');
			}
		}
	});
	
}


function getInfo(comp_id){
	$.ajax({
		url: "inc/getCustInfo.asp",
		dataType : "html",
		data: "comp_id="+escape(comp_id),
		type: "POST",
		error: function() { alert("error") },
		success: function(msg){
			if(doback(msg,'ERROR')!="")
			{
				alert(doback(msg,'ERROR'));
				thisForm.reset();

			}
			else
			{
			thisForm.company_id.value = doback(msg,'COMPANY_ID'); 
			thisForm.company_nm.value = doback(msg,'COMPANY_NM');
			thisForm.cust_id.value = doback(msg,'CUST_ID');
			thisForm.cust_nm.value = doback(msg,'CUST_NM');
			thisForm.actgr_id.value = doback(msg,'ACTGR_ID');
			thisForm.actgr_nm.value = doback(msg,'ACTGR_NM');
			thisForm.def_node_id.value = doback(msg,'NODE_ID');
			thisForm.def_node_nm.value = doback(msg,'NODE_NM');
			}
		}
	});
	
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




function showRequest(formData, jqForm, options) { 
    var queryString = $.param(formData); 
	//$.post('test.asp', escape(queryString));
    alert('About to submit: \n\n' + queryString); 
	//var company_id = $('#company_id').fieldValue(); 
	return true; 
} 
 
function showResponse(responseText, statusText)  { 
    alert('status: ' + statusText + '\n\nresponseText: \n' + responseText + 
        '\n\nThe output div should have already been updated with the responseText.'); 
} 


