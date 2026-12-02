<!--#include virtual="/setup.asp" -->
<%
iduser=session("iduser")
idfoglio=request("foglio")
iddip=request("iddip")
if request.form("salva")<>"" then
	Call aggiorna()
	end if
Set rs_dipendenti=conn.Execute("select * from dipendenti where iddip="&iddip)
nominativodip=rs_dipendenti("cognome")&" "&rs_dipendenti("nome")
foglio_spettanze=true
ordinaper=Request.Cookies("/foglio-spettanze.asp")("ordina")
if ordinaper="codice" then
	orderby="codice"
	Response.Cookies(questofile).Expires =dateadd("yyyy",5,Date())
	Response.Cookies(questofile)("ordina")=ordinaper
elseif ordinaper="articolo" then
	orderby="articolo"
	Response.Cookies(questofile).Expires =dateadd("yyyy",5,Date())
	Response.Cookies(questofile)("ordina")=ordinaper
else
	orderby="codice"
end if
	sql="SELECT	utenti_foglio_spettanze.* FROM utenti_foglio_spettanze WHERE id="&idfoglio
	set rs_foglio=conn.Execute(sql)
	sql="" & _
		"SELECT prodotti.idpro, prodotti.codice, prodotti.articolo, IFNULL(varianti_a.prezzo_ve_va,prodotti.prezzo) AS prezzo, varianti_a.IDvara AS IDvara, varianti_b.IDvarb AS IDvarb, varianti_a.variante_a, varianti_b.variante_b  " & _
		"FROM prodotti                                                     " & _
		"LEFT JOIN varianti_a ON varianti_a.idpro=prodotti.idpro           " & _
		"LEFT JOIN varianti_b ON varianti_b.idpro=prodotti.idpro           " & _
		"WHERE prodotti.idpro in (                                         " & _
		"	SELECT idpro FROM `preferiti` WHERE iduser="&iduser&"          " & _
		"	UNION                                                          " & _
		"	select idpro from utenti_spettanze where idfoglio="&idfoglio&" " & _
		")                                                                 " & _
		"UNION                                                             " & _
		"SELECT prodotti.idpro, prodotti.codice, prodotti.articolo, prodotti.prezzo AS prezzo, NULL AS IDvara, NULL AS IDvarb, NULL AS variante_a, NULL AS variante_b " & _
		"FROM prodotti                                                     " & _
		"WHERE prodotti.idpro in (                                         " & _
		"	SELECT idpro FROM `preferiti` WHERE iduser="&iduser&"          " & _
		"	UNION                                                          " & _
		"	select idpro from utenti_spettanze where idfoglio="&idfoglio&" " & _
		")                                                                 " & _
		"GROUP BY idpro, IDvara, IDvarb                                    " & _
		" order by "&orderby
	set rs_prodotti=conn.execute(sql)
%>
<!--#include virtual="/config/header_inc.asp" -->
<!--#include virtual="/pag_adm_ordini_inc.asp" -->
<section id="content">
	<div id="breadcrumb-container">
		<div class="container">
			<ul class="breadcrumb">
				<li><a href="/">Home</a></li>
				<li class=""><a href="/fogli-spettanze.asp">Fogli spettanze</a></li>
				<li class=""><a href="/foglio-spettanze.asp?idfoglio=<%=idfoglio%>">Foglio spettanze del <%=rs_foglio("creato")%></a></li>
				<li class="">Imposta quantità</li>
			</ul>
		</div>
	</div>
	<div class="container">
	    <form method="POST" action="<%=questofile%>" >
			<input type="hidden" name="iddip" value="<%=iddip%>">
			<input type="hidden" name="idfoglio" value="<%=idfoglio%>">
			<div class="row">
				<div class="col-md-12">
					<strong>Imposta quantità dipendente <%=nominativodip%></strong>	
					<div class="table-responsive">									
						<table class="table checkout-table" >
							<thead>
								<tr>
									<th class="table-title">Prodotto</th>
									<th class="table-title">Quantità</th>
								</tr>
							</thead>								
							<tbody>
							<%
							do while not rs_prodotti.EOF
								sql="" & _
									"SELECT utenti_spettanze.*                            " & _
									"FROM utenti_spettanze                                             " & _
									"WHERE idfoglio="&idfoglio&" and idpro= "&rs_prodotti("idpro")
								
								articolo="<a href=""/product.asp?idpro="&rs_prodotti("idpro")&""" target=""_blank"" tabindex=""-1""  >"&rs_prodotti("codice")&" "&rs_prodotti("articolo")
								if Not IsNull(rs_prodotti("variante_a")) or Not IsNull(rs_prodotti("variante_b")) then
									articolo = articolo & "<br>"
								end if
								if Not IsNull(rs_prodotti("variante_a")) then
									articolo = articolo & "<button type='button'>" & rs_prodotti("variante_a") & "</button> " 
									sql=sql&" and IDvara="&rs_prodotti("IDvara")
								else
									sql=sql&" and IDvara IS NULL"
								end if
								if Not IsNull(rs_prodotti("variante_b")) then	
									articolo = articolo & "<button type='button'>" & rs_prodotti("variante_b") & "</button> " 
									sql=sql&" and IDvarb="&rs_prodotti("IDvarb")
								else
									sql=sql&" and IDvarb IS NULL"
								end if
								articolo = articolo & "</a>"
								sql=sql&" and iddip="&iddip
								set rs_spettanze=conn.execute(sql)
								if not rs_spettanze.eof then
									quantita=rs_spettanze("quantita")
								else
									quantita=0
									no_results=True
								end if
								if quantita=0 then 
									quantita=""									
								end if
								sql = "" & _
									"SELECT SUM(IFNULL(varianti_a.idpro,0)+IFNULL(varianti_b.idpro,0)) AS counter " & _
									"FROM prodotti                                                     " & _
									"LEFT JOIN varianti_a ON varianti_a.idpro=prodotti.idpro           " & _
									"LEFT JOIN varianti_b ON varianti_b.idpro=prodotti.idpro           " & _
									"WHERE prodotti.idpro =" &rs_prodotti("idpro")& "                  " & _
									"AND prodotti.idpro in (                                           " & _
									"	SELECT idpro FROM `preferiti` WHERE iduser="&iduser&"          " & _
									"	UNION                                                          " & _
									"	select idpro from utenti_spettanze where idfoglio="&idfoglio&" " & _
									")                                                                 " & _
									"GROUP BY prodotti.idpro                           " 
								set rs_has_variables=conn.execute(sql)
								at_least_one_variant = False
								if not rs_has_variables.eof then
									if not IsNull(rs_has_variables("counter")) then
										at_least_one_variant = CLng(rs_has_variables("counter"))>0
									else
										at_least_one_variant = True
									end if

								end if
								if at_least_one_variant and IsNull(rs_prodotti("IDvara")) and IsNull(rs_prodotti("IDvarb")) then
									if quantita = "" then
										testocella="<input type=""text"" name=""quantita_"&rs_prodotti("idpro")&"_"&rs_prodotti("IDvara")&"_"&rs_prodotti("IDvarb")&"_"&iddip&""" class=""spett"" "&disabled&"value="""&quantita&""">"
										display="display:none;"
										warning=""
									else
										testocella="<input type=""text"" name=""quantita_"&rs_prodotti("idpro")&"_"&rs_prodotti("IDvara")&"_"&rs_prodotti("IDvarb")&"_"&iddip&""" class=""spett"" "&disabled&"value="""&quantita&""">"
										display=""
										warning="<div style='color:red'>Rimuovere questo prodotto e scegliere la variante desiderata, indicata esplicitamente, al suo posto</div>"
									end if
								else
									testocella="<input type=""text"" name=""quantita_"&rs_prodotti("idpro")&"_"&rs_prodotti("IDvara")&"_"&rs_prodotti("IDvarb")&"_"&iddip&""" class=""spett"" "&disabled&"value="""&quantita&""">"
									display=""
									warning=""
								end if
							%>
								<tr style="<%=display%>">
									<td style="text-align: left;">
										<%=articolo%> <%if session("vedi_prezzi")=1 then %><span class="pull-right prezzo"><%=simbolo_valuta&rs_prodotti("prezzo")%></span><%end if %>
										<%=warning%>
										</td>
									<td ><%=testocella%></td>
								</tr>
								<%
								rs_prodotti.MoveNext
								loop
								set rs_prodotti = Nothing
								%>
							</tbody>
						</table>							
					</div><!-- End .table-reponsive -->	
				</div><!-- End .col-md-12 -->
			</div><!-- End .row -->
			<div class="row" style="margin-top:10px;">
				<div class="col-md-2 col-sm-2 col-xs-12 " style="text-align: center;">
					<input type="submit" class="btn btn-info" name="salva" value="SALVA MODIFICHE"/>
					<input type="submit" class="btn btn-info" name="salva" value="SALVA MODIFICHE" style="position:fixed;bottom:15px;left:15px;z-index:9999;"/>
				</div><!-- col-md-2 -->
			</div><!-- row -->
	    </form>
	</div><!-- End .container -->
</section><!-- End #content -->
	<!--#include virtual="/footer_inc.asp" -->
    <!-- END -->
	<!--#include virtual="/script_inc.asp" -->
    <!-- AGGIUNTE -->
<script>
</script>
</body>
</html>

<%
	function aggiorna()
		iduser=session("iduser")
		idfoglio=request("idfoglio")
		iddip=request("iddip")
		sql="" & _
		"SELECT prodotti.idpro, prodotti.codice, prodotti.articolo, IFNULL(varianti_a.prezzo_ve_va,prodotti.prezzo) AS prezzo,varianti_a.IDvara,varianti_b.IDvarb,varianti_a.variante_a,varianti_b.variante_b  " & _
		"FROM prodotti                                                     " & _
		"LEFT JOIN varianti_a ON varianti_a.idpro=prodotti.idpro           " & _
		"LEFT JOIN varianti_b ON varianti_b.idpro=prodotti.idpro           " & _
		"WHERE prodotti.idpro in (                                         " & _
		"	SELECT idpro FROM `preferiti` WHERE iduser="&iduser&"          " & _
		"	UNION                                                          " & _
		"	select idpro from utenti_spettanze where idfoglio="&idfoglio&" " & _
		")                                                                 " & _
		"UNION                                                             " & _
		"SELECT prodotti.idpro, prodotti.codice, prodotti.articolo, prodotti.prezzo AS prezzo,NULL AS IDvara,NULL AS IDvarb,NULL AS variante_a,NULL AS variante_b        " & _
		"FROM prodotti                                                     " & _
		"WHERE prodotti.idpro in (                                         " & _
		"	SELECT idpro FROM `preferiti` WHERE iduser="&iduser&"          " & _
		"	UNION                                                          " & _
		"	select idpro from utenti_spettanze where idfoglio="&idfoglio&" " & _
		")                                                                 " & _
		"GROUP BY idpro, IDvara, IDvarb                           " & _
		" order by codice"
		Set rs_spettanza = Server.CreateObject("ADODB.Recordset")
		set rs_prodotti=conn.execute(sql)
		cisonoquantita=false
		do while not rs_prodotti.EOF
			modifiche_row=""
			articolo="<b>"&rs_prodotti("codice")&"</b>"
			IDvara=rs_prodotti("IDvara")
			IDvarb=rs_prodotti("IDvarb")
			idpro=rs_prodotti("idpro")
			stringa=idpro&"_"&IDvara&"_"&IDvarb&"_"&iddip
	        quantita=trim(request.form("quantita_"&stringa))
			sql2="select * from  utenti_spettanze where idfoglio="&idfoglio&" and idpro="&idpro&" and iddip="&iddip
			if Not IsNull(IDvara) then
				sql2=sql2&" and IDvara="&rs_prodotti("IDvara")
			else
				sql2=sql2&" and IDvara IS NULL"
			end if
			if Not IsNull(IDvarb) then	
				sql2=sql2&" and IDvarb="&rs_prodotti("IDvarb")
			else
				sql2=sql2&" and IDvarb IS NULL"
			end if
			rs_spettanza.open sql2,conn,3 ,3
			if quantita<>"" and quantita<>"0" and isnumeric(quantita) then
				cisonoquantita=true
				if rs_spettanza.eof then
					modifiche_row=modifiche_row&" aggiungo "&quantita&" per "&dipendente
					rs_spettanza.addnew
					rs_spettanza("idpro")=idpro
					rs_spettanza("IDvara")=IDvara
					rs_spettanza("IDvarb")=IDvarb
					rs_spettanza("iddip")=iddip
					rs_spettanza("iduser")=iduser
					rs_spettanza("quantita")=quantita
					rs_spettanza("idfoglio")=idfoglio
				else
					if not IsNull(quantita) then
						if cint(quantita)<>rs_spettanza("quantita") then
							modifiche_row=modifiche_row&" modifico "&quantita&" per "&dipendente
							rs_spettanza("quantita")=quantita
						end if
					end if
				end if
				rs_spettanza.update
			elseif quantita="0" or quantita="" then
				if not rs_spettanza.eof then
					modifiche_row=modifiche_row&" elimino per "&dipendente
					rs_spettanza.delete
				end if
			end if
			rs_spettanza.close
			if modifiche_row<>"" then
				m_log_txt=m_log_txt&"<br>"&articolo&":"&modifiche_row
			end if
				rs_prodotti.MoveNext
		Loop
		set rs_prodotti = Nothing		
		response.write "aggiornato"
		response.redirect("foglio-spettanze.asp?idfoglio="&idfoglio&"#tabella")
		end function	
	%>