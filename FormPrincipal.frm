VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmPrincipal 
   Caption         =   "Remessa"
   ClientHeight    =   5400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15255
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   5400
   ScaleWidth      =   15255
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdObterArquivo 
      Caption         =   "Obter Arquivo"
      Height          =   600
      Left            =   11520
      TabIndex        =   2
      Top             =   3840
      Width           =   975
   End
   Begin MSComDlg.CommonDialog cdGetFile 
      Left            =   0
      Top             =   4920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txtArquivo 
      Height          =   375
      Left            =   2280
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   3960
      Width           =   9015
   End
   Begin VB.CommandButton cmdProcessar 
      Caption         =   "Processar"
      Height          =   360
      Left            =   13800
      TabIndex        =   0
      Top             =   4560
      Width           =   990
   End
   Begin VB.Label lblMensagens 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mensagens:"
      Height          =   195
      Left            =   2280
      TabIndex        =   3
      Top             =   4800
      Width           =   870
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdObterArquivo_Click()


    ' Configurações do diálogo
    cdGetFile.Filter = "Arquivos Excel (*.xlsx)|*.xlsx"
    cdGetFile.DialogTitle = "Selecione um arquivo"
    cdGetFile.ShowOpen

    ' Pega o caminho do arquivo selecionado
    If cdGetFile.FileName <> "" Then
        txtArquivo = cdGetFile.FileName
    Else
        txtArquivo = ""
        MsgBox "Selecione um Arquivo válido", vbCritical, "Arquivo"
    End If


End Sub

Private Sub cmdProcessar_Click()
    Dim linhasForaLayout As String
    lblMensagens = ""

    ' Verifica se o TextBox está vazio ou nulo
    If Trim(txtArquivo.Text) = "" Or IsNull(txtArquivo.Text) Then
        MsgBox "Nenhum Arquivo selecionado", vbCritical, "Arquivo"
        Exit Sub
    End If

    ' Verifica se o arquivo existe
    If Dir(txtArquivo.Text) = "" Then
        MsgBox "Arquivo não encontrado: " & txtArquivo.Text, vbCritical, "Arquivo"
        Exit Sub
    End If

    ' o arquivo existe
    MsgBox "Arquivo encontrado: " & txtArquivo.Text, vbInformation, "Arquivo"

     ' Chama a validação do layout
    If Not ValidarLayout(txtArquivo.Text, linhasForaLayout) Then
        Dim resp As VbMsgBoxResult
        resp = MsgBox("Layout inválido! Verifique as colunas do arquivo." & vbCrLf & "Deseja continuar mesmo assim?", vbCritical + vbYesNo, "Validação")

        If resp = vbNo Then
            Exit Sub
        End If
    Else
        MsgBox "Layout validado com sucesso!", vbInformation, "Validação"
 End If

    Call ImportarDadosTemporarios(txtArquivo.Text, linhasForaLayout)

    Call GetSet_Endereco

    Call AtualizarBase(linhasForaLayout)

    '''Buscar inconsistências após atualização
    Dim conn As Object
    Dim rs As Object
    Dim sql As String

    Set conn = CreateObject("ADODB.Connection")
    conn.Open CONN_STRING

    sql = "SELECT linha, inconsistencia FROM tbl_importacao WHERE inconsistencia IS NOT NULL AND TRIM(inconsistencia) <> ''"
    Set rs = conn.Execute(sql)

    Do While Not rs.EOF
        linhasForaLayout = linhasForaLayout & "Linha " & rs("linha") & ": " & rs("inconsistencia") & vbCrLf
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    conn.Close
    Set conn = Nothing

    If linhasForaLayout <> "" Then
        frmLinhasInvalidas.txtLinhas.Text = "Linhas fora do layout:" & vbCrLf & linhasForaLayout
        frmLinhasInvalidas.Show vbModal
    End If


    MsgBox "Processo Finalizado!", vbInformation, "Finalização"

End Sub

Private Function AtualizarBase(ByRef linhasForaLayout As String)
    Dim i As Integer
    Dim conn As Object
    Dim rs As Object
    Dim sql As String
    Dim errosExecucao As String

    On Error GoTo erro

    Set conn = CreateObject("ADODB.Connection")
    conn.Open CONN_STRING

    errosExecucao = ""

    For i = 0 To 13
        sql = "SELECT fc_MinhaFuncao(" & i & ");"
        On Error Resume Next
        Set rs = conn.Execute(sql)
        If Err.Number <> 0 Then
            errosExecucao = errosExecucao & "Erro ao executar MinhaFuncao(" & i & "): " & Err.Description & vbCrLf
            Err.Clear
        End If
        On Error GoTo 0
        If Not rs Is Nothing Then
            rs.Close
            Set rs = Nothing
        End If
    Next i

    conn.Close
    Set conn = Nothing

    If errosExecucao <> "" Then
        linhasForaLayout = linhasForaLayout & vbCrLf & "Erros ao atualizar base:" & vbCrLf & errosExecucao
        frmLinhasInvalidas.txtLinhas.Text = "Erros ao atualizar base:" & vbCrLf & errosExecucao
        frmLinhasInvalidas.Show vbModal
    End If

    Exit Function

erro:
    MsgBox "Erro ao atualizar base: " & Err.Description, vbCritical, "Erro"
    If Not conn Is Nothing Then
        If conn.State = 1 Then conn.Close
        Set conn = Nothing
    End If
End Function


Private Function ValidarLayout(ByVal caminho As String, ByRef linhasForaLayout As String) As Boolean
    Dim xlApp As Object
    Dim xlWb As Object
    Dim xlWs As Object
    Dim headers() As String
    Dim i As Integer, j As Integer
    Dim ultimaLinha As Long
    Dim linhaInvalida As String
    Dim conn As Object
    Dim rs As Object
    Dim strCampos As String
    Dim colLimite As Integer

    On Error GoTo erro

    ' Conecta ao banco PostgreSQL via OLEDB/ODBC
    Set conn = CreateObject("ADODB.Connection")
    conn.Open CONN_STRING

    ' Busca os campos esperados na tabela layout
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open "SELECT valor_str FROM tbl_layout where descricao_str = 'remessa'", conn

    If Not rs.EOF Then
        strCampos = rs.Fields("valor_str").Value
    Else
        lblMensagens.Caption = "Não foi possível obter os campos do banco"
        GoTo invalido
    End If

    rs.Close
    conn.Close
    Set rs = Nothing
    Set conn = Nothing

    ' Transforma a string em array
    headers = Split(strCampos, ",")

    ' Abre o Excel
    Set xlApp = CreateObject("Excel.Application")
    Set xlWb = xlApp.Workbooks.Open(caminho)
    Set xlWs = xlWb.Sheets(1)

    ' Valida o cabeçalho
    For i = LBound(headers) To UBound(headers)
        If UCase(Trim(xlWs.Cells(1, i + 1).Value)) <> UCase(Trim(headers(i))) Then
            lblMensagens.Caption = "Campo " & headers(i) & " inexistente ou fora de ordem"
            GoTo invalido
        End If
    Next i

    ' Valida as linhas de dados
    ultimaLinha = xlWs.UsedRange.Rows.Count
    linhasForaLayout = ""
    colLimite = UBound(headers) - 4 ' Ignora as 4 últimas colunas

    For i = 2 To ultimaLinha
        linhaInvalida = ""
        ' Só valida até a coluna colLimite
        For j = LBound(headers) To colLimite
            If IsEmpty(xlWs.Cells(i, j + 1).Value) Or Trim(xlWs.Cells(i, j + 1).Value) = "" Then
                linhaInvalida = linhaInvalida & headers(j) & ";"
            End If
        Next j
        ' Se a linha estiver incompleta nas colunas obrigatórias, adiciona à lista
        If linhaInvalida <> "" Then
            linhasForaLayout = linhasForaLayout & "Linha " & i & ": " & linhaInvalida & vbCrLf
        End If
    Next i

    If linhasForaLayout <> "" Then
        frmLinhasInvalidas.txtLinhas.Text = "Linhas fora do layout:" & vbCrLf & linhasForaLayout
        frmLinhasInvalidas.Show vbModal
        GoTo invalido
    End If

    ' Se passou em todas as verificações
    ValidarLayout = True

saida:
    xlWb.Close False
    xlApp.Quit
    Set xlWs = Nothing
    Set xlWb = Nothing
    Set xlApp = Nothing
    Exit Function

invalido:
    ValidarLayout = False
    GoTo saida

erro:
    ValidarLayout = False
    Resume saida
End Function

Private Sub ImportarDadosTemporarios(ByVal caminho As String, ByRef linhasForaLayout As String)
    Dim xlApp As Object
    Dim xlWb As Object
    Dim xlWs As Object
    Dim conn As Object
    Dim i As Long, j As Integer
    Dim headers() As String
    Dim sqlCreate As String, sqlInsert As String, sqlDrop As String
    Dim ultimaLinha As Long
    Dim tabela As String
    Dim campoTipo As String
    Dim valorCelula As String
    Dim errosInsercao As String
    Dim numCols As Integer
    Dim colLimite As Integer
    Dim campoVazioObrigatorio As Boolean

    tabela = "tbl_importacao" ' Nome da tabela a ser criada

    ' Abre o Excel
    Set xlApp = CreateObject("Excel.Application")
    Set xlWb = xlApp.Workbooks.Open(caminho)
    Set xlWs = xlWb.Sheets(1)

    ' Lê os cabeçalhos
    numCols = xlWs.UsedRange.Columns.Count
    ReDim headers(1 To numCols)
    For j = 1 To numCols
        headers(j) = Trim(xlWs.Cells(1, j).Value)
    Next j

    ' Monta o SQL para DROP e CREATE
    sqlDrop = "DROP TABLE IF EXISTS " & tabela & ";"
    sqlCreate = "CREATE TABLE " & tabela & " ("
    For j = 1 To numCols
        Select Case LCase(headers(j))
            Case "parcela"
                campoTipo = "INTEGER"
            Case "vencimento", "nascimento"
                campoTipo = "DATE"
            Case "valor"
                campoTipo = "DOUBLE PRECISION"
            Case Else
                campoTipo = "VARCHAR(255)"
        End Select
        sqlCreate = sqlCreate & headers(j) & " " & campoTipo
        If j < numCols Then sqlCreate = sqlCreate & ", "
    Next j
    sqlCreate = sqlCreate & ");"

    ' Conecta ao banco
    Set conn = CreateObject("ADODB.Connection")
    conn.Open CONN_STRING

    ' Executa DROP e CREATE
    conn.Execute sqlDrop
    conn.Execute sqlCreate
    conn.Execute "alter table tbl_importacao add column IF NOT exists inconsistencia text null;"
    conn.Execute "alter table tbl_importacao add column IF NOT exists linha bigserial not null;"

    ' Insere os dados
    ultimaLinha = xlWs.UsedRange.Rows.Count
    errosInsercao = ""
    colLimite = numCols - 4 ' Até a coluna obrigatória

    For i = 2 To ultimaLinha
        campoVazioObrigatorio = False
        ' Verifica se algum campo obrigatório está vazio
        For j = 1 To colLimite
            valorCelula = xlWs.Cells(i, j).Value
            If IsEmpty(valorCelula) Or Trim(valorCelula) = "" Then
                campoVazioObrigatorio = True
                Exit For
            End If
        Next j

        If campoVazioObrigatorio Then
            linhasForaLayout = linhasForaLayout & "Linha " & i & ": Campo obrigatório vazio." & vbCrLf
            errosInsercao = errosInsercao & "Linha " & i & ": Linha ignorada - campo obrigatório vazio." & vbCrLf
            GoTo pula
        End If

        sqlInsert = "INSERT INTO " & tabela & " ("
        For j = 1 To numCols
            sqlInsert = sqlInsert & headers(j)
            If j < numCols Then sqlInsert = sqlInsert & ", "
        Next j
        sqlInsert = sqlInsert & ") VALUES ("
        For j = 1 To numCols
            valorCelula = xlWs.Cells(i, j).Value
            Select Case LCase(headers(j))
                Case "parcela"
                    If Trim(valorCelula) = "" Then
                        sqlInsert = sqlInsert & "NULL"
                    Else
                        sqlInsert = sqlInsert & valorCelula
                    End If
                Case "valor"
                    If Trim(valorCelula) = "" Then
                        sqlInsert = sqlInsert & "NULL"
                    Else
                        sqlInsert = sqlInsert & Replace(valorCelula, ",", ".")
                    End If
                Case "vencimento", "nascimento"
                    If Trim(valorCelula) = "" Then
                        sqlInsert = sqlInsert & "NULL"
                    Else
                        sqlInsert = sqlInsert & "'" & Format(valorCelula, "yyyy-mm-dd") & "'"
                    End If
                Case Else
                    If Trim(valorCelula) = "" Then
                        sqlInsert = sqlInsert & "NULL"
                    Else
                        sqlInsert = sqlInsert & "'" & Replace(valorCelula, "'", "''") & "'"
                    End If
            End Select
            If j < numCols Then sqlInsert = sqlInsert & ", "
        Next j
        sqlInsert = sqlInsert & ");"
        On Error Resume Next
        conn.Execute sqlInsert
        If Err.Number <> 0 Then
            errosInsercao = errosInsercao & "Linha " & i & ": " & Err.Description & vbCrLf
            Err.Clear
        End If
        On Error GoTo 0
pula:
    Next i

    ' Exibe erros, se houver
    If errosInsercao <> "" Then
        linhasForaLayout = linhasForaLayout & vbCrLf & "Erros de inserção:" & vbCrLf & errosInsercao
        frmLinhasInvalidas.txtLinhas.Text = "Erros de inserção:" & vbCrLf & errosInsercao
        frmLinhasInvalidas.Show vbModal
    End If

    ' Limpa
    xlWb.Close False
    xlApp.Quit
    Set xlWs = Nothing
    Set xlWb = Nothing
    Set xlApp = Nothing
    conn.Close
    Set conn = Nothing
End Sub

Private Sub GetSet_Endereco()
    Dim conn As Object
    Dim rs As Object
    Dim http As Object
    Dim sql As String
    Dim nomeCliente As String
    Dim json As String
    Dim logradouro As String, numero As String, bairro As String, cidade As String, uf As String


    ' Conecta ao banco
    Set conn = CreateObject("ADODB.Connection")
    conn.Open CONN_STRING

    ' Busca clientes distintos
    sql = "SELECT DISTINCT nome_cliente FROM tbl_importacao"
    Set rs = conn.Execute(sql)

    Do While Not rs.EOF
        nomeCliente = rs("nome_cliente")

        ' Faz a requisição GET
        Set http = CreateObject("MSXML2.XMLHTTP")
        http.Open "GET", "https://randomuser.me/api/", False
        http.send
        json = http.responseText

        ' Extrai os campos do endereço manualmente do JSON
        numero = ExtrairCampoJSON(json, """number"":", ",")
        logradouro = ExtrairCampoJSON(json, """name"":""", """")
        cidade = ExtrairCampoJSON(json, """city"":""", """")
        uf = ExtrairCampoJSON(json, """state"":""", """")
        bairro = "A API não retorna bairro" ' A API não retorna bairro

        ' Monta logradouro completo: numero + espaço + nome da rua
        logradouro = Trim(numero) & " " & Trim(logradouro)

        ' Atualiza o endereço na tabela para o cliente
        On Error Resume Next
        sql = "UPDATE tbl_importacao SET logradouro = '" & Replace(logradouro, "'", "''") & "', " _
            & "bairro = '" & Replace(bairro, "'", "''") & "', " _
            & "cidade = '" & Replace(cidade, "'", "''") & "', " _
            & "uf = '" & Replace(uf, "'", "''") & "' " _
            & "WHERE nome_cliente = '" & Replace(nomeCliente, "'", "''") & "'"
        conn.Execute sql
        Err.Clear
        On Error GoTo 0

        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    conn.Close
    Set conn = Nothing
End Sub

' Função auxiliar para extrair campos do JSON por delimitadores
Private Function ExtrairCampoJSON(json As String, ini As String, fim As String) As String
    Dim posIni As Long, posFim As Long
    posIni = InStr(json, ini)
    If posIni = 0 Then ExtrairCampoJSON = "": Exit Function
    posIni = posIni + Len(ini)
    posFim = InStr(posIni, json, fim)
    If posFim = 0 Then ExtrairCampoJSON = "": Exit Function
    ExtrairCampoJSON = Mid(json, posIni, posFim - posIni)
    ' Remove aspas finais, se houver
    If Right(ExtrairCampoJSON, 1) = """" Then ExtrairCampoJSON = Left(ExtrairCampoJSON, Len(ExtrairCampoJSON) - 1)
End Function


