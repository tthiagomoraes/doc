<%@LANGUAGE="VBSCRIPT" CODEPAGE="1252"%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<link href="includes/estilos.css" rel="stylesheet" type="text/css">
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<title>Ordem de Manutenção</title>

</head>

<body>

<%

        '###Informações da Versão **************************************
        '###Programador(a):    Wellington Moreira Silva
        '###Analista:          Rui Duarte Gomes
        '###Data criação:      13/07/2006
        '###Data modificação : 
        '###Descrição:         O timer irá ser executado uma vez ao dia.
        '###                   E faz a carga das ordens de manutenção do SAP para SPT
        '###************************************************************       

        Dim vCentro 
        Dim i, tipo 
        Dim inicio  
        Dim numOrd, numOper 
        Dim numQuery 
        Dim txEquipamento 
                
        inicio = Now()
        vCentro = 1400
        numQuery = 300
        tipo = 1
        
        '###INICIA TRANSAÇÃO

        Dim objfunc 'As Object
        Dim rfcfunc 'As Object
        Dim T_STAT 'As Object
        Dim T_GRPP 'As Object
        Dim T_ORDE 'As Object
        Dim T_OPER 'As Object


        'SAP CONEXAO +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
		set objfunc = Server.CreateObject("SAP.FUNCTIONS")
		
		'DESENVOLVIMENTO===================================================================
		'objfunc.Connection.applicationserver = "10.18.100.61" 'IP do Servidor de Aplicação
		'objfunc.Connection.system = "00"
		'objfunc.Connection.systemnumber = "21"				
		'objfunc.Connection.client = "220"             			'Mandante
		'objfunc.Connection.user = "TESTEXBAS"          		'Usuário
		'objfunc.Connection.Language = "pt"             		'Língua (pt=Portugês)
		'objfunc.Connection.Password = "sptspt"      			'Senha
		
		'PRODUÇÃO===========================================================================
		objfunc.Connection.applicationserver = "pbsap.petrobras.com.br" 'IP do Servidor de Aplicação
		objfunc.Connection.system = "00"
		objfunc.Connection.systemnumber = "20"
		objfunc.Connection.client = "400"             		'Mandante
		objfunc.Connection.user = "INTERFA_SPT"          	'Usuário
		objfunc.Connection.Language = "pt"             		'Língua (pt=Portugês)
		objfunc.Connection.Password = "4wltkv74"      		'Senha

        If objfunc.Connection.Logon(0, True) = False Then                'Validação de logon
            'CONEXAO FALHOU
            Response.Write("Conexão com SAP falhou.")
            objfunc.Connection.logoff()
        Else
            Response.Write("Conectado ao SAP.")

            '###SAP+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
            Set rfcfunc = objfunc.Add("Y_SPM_SPT_RFC01")
            rfcfunc.exports("WERKS") = "1150" 'CENTRO
            rfcfunc.exports("PLKNZ") = 1 'TIPO
            'rfcfunc.exports("AUFNR") = "002000002847"      'Número da Ordem
            'rfcfunc.exports("LIB") = "X" 'Default

            '###STAT
            Set T_STAT = rfcfunc.Tables("STAT")
            T_STAT.Rows.Add()
            T_STAT.Value(1, 1) = "MREL"
            T_STAT.Value(1, 2) = ""
            T_STAT.Rows.Add()
            T_STAT.Value(2, 1) = "CANC"
            T_STAT.Value(2, 2) = ""
            T_STAT.Rows.Add()
            T_STAT.Value(3, 1) = "BLOQ"
            T_STAT.Value(3, 2) = ""
            T_STAT.Rows.Add()
            T_STAT.Value(4, 1) = "CDEL"
            T_STAT.Value(4, 2) = ""
            T_STAT.Rows.Add()
            T_STAT.Value(5, 1) = "CONF"
            T_STAT.Value(5, 2) = ""
            T_STAT.Rows.Add()
            T_STAT.Value(6, 1) = "PLAN"
            T_STAT.Value(6, 2) = "X"
            T_STAT.Rows.Add()
            T_STAT.Value(7, 1) = "LIB"
            T_STAT.Value(7, 2) = "X"
            T_STAT.Rows.Add()
            T_STAT.Value(7, 1) = "ELIM"
            T_STAT.Value(7, 2) = ""

            '###GRPP
            Set T_GRPP = rfcfunc.Tables("GRPP")
            
            T_GRPP.Rows.Add()
            T_GRPP.Value(1, 1) = "800"
                        
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(1, 1) = "800"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(2, 1) = "900"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(3, 1) = "AUT"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(4, 1) = "CAL"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(5, 1) = "COM"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(6, 1) = "ELE"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(7, 1) = "ENG"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(8, 1) = "IEQ"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(9, 1) = "INS"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(10, 1) = "MEC"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(11, 1) = "SCM"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(12, 1) = "SDC"
            'T_GRPP.Rows.Add()
            'T_GRPP.Value(13, 1) = "TQS"

            rfcfunc.Call()

            '###ORDENS---------------------------------------
            Set T_ORDE = rfcfunc.Tables("ORDE")

            numOrd = 0
            numOrd = T_ORDE.RowCount
            txEquipamento = ""

            For i = 1 To numOrd
                Response.Write(T_ORDE(i, 1) & " | " & _
                T_ORDE(i, 16) & " | " & _
                T_ORDE(i, 12) & " | " & _
                T_ORDE(i, 13) & " | " & _
                T_ORDE(i, 14) & " | " & _
                T_ORDE(i, 18) & " | " & _
                T_ORDE(i, 19) & " | " & _
                T_ORDE(i, 20) & " | " & _
                T_ORDE(i, 21) & " | " & _
                T_ORDE(i, 23) & " | " & _
                T_ORDE(i, 8) & " | " & "</br></br>")
            Next

            
            Set T_OPER = rfcfunc.Tables("OPER")

            numOper = T_OPER.RowCount

            For i = 1 To numOper
                Response.Write(T_OPER(i, 1) & " | " & _
                T_OPER(i, 2) & " | " & _
                T_OPER(i, 3) & " | " & _
                T_OPER(i, 4) & " | " & _
                T_OPER(i, 5) & " | " & _
                T_OPER(i, 6) & " | " & "</br></br>")
            Next

            '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


            '###FINALIZA CONEXÃO DO SAP
            objfunc.Connection.logoff()
            Set objfunc = Nothing
            Set rfcfunc = Nothing
            Set T_STAT = Nothing
            Set T_GRPP = Nothing
            Set T_ORDE = Nothing
            Set T_OPER = Nothing

        End If

    Function retAspas(vVar)
        Dim ret 
        ret = ""
        If Not (Trim(vVar) = "") And Not (vVar Is Nothing) Then
            ret = Replace(vVar, Chr(39), " ")
            ret = Replace(ret, Chr(34), " ")
        Else
            ret = ""
        End If
        retAspas = ret
    End Function


%>

</body>
</html>
