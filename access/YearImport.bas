Attribute VB_Name = "YearImport"
Option Compare Database
Option Explicit
' 年度の CSV を 1 つずつ T_明細 としてつなぎ、保存済みクエリの結果だけを Access に残す。
' CSV は取り込まずにつなぐだけなので、明細が何 GB あっても Access のファイルは大きくならない。

Private Const TABLE_DETAIL As String = "T_明細"
Private Const DELETE_QUERY_PREFIX As String = "QA_年度削除_"
Private Const APPEND_QUERY_PREFIX As String = "QA_年度追加_"
Private Const PARAMETER_YEAR As String = "対象年度"
Private Const MAX_LOCKS As Long = 1000000

' 1 年度分を処理し、読んだ行数を返す。失敗したときはエラーの文を返す（Python が受け取る）。
' 手で動かすとき（イミディエイトウィンドウ）: ? ImportYear("2025年度", "C:\作業\output\2025年度")
Public Function ImportYear(ByVal yearName As String, ByVal csvFolder As String) As String
    On Error GoTo ErrHandler

    Dim fileName As String
    fileName = Dir(csvFolder & "\*.csv")
    If fileName = "" Then
        ImportYear = "CSV がありません: " & csvFolder
        Exit Function
    End If

    ' 既定の上限（9500）のままだと、結果を何十万行も追加するクエリが途中で止まる
    DBEngine.SetOption dbMaxLocksPerFile, MAX_LOCKS

    ' 先に同じ年度の結果を消すので、何度やり直しても二重にならない
    RunYearQueries DELETE_QUERY_PREFIX, yearName

    Dim rowCount As Long
    Do While fileName <> ""
        LinkCsv csvFolder, fileName
        rowCount = rowCount + CountDetail()
        RunYearQueries APPEND_QUERY_PREFIX, yearName
        fileName = Dir()
    Loop
    ImportYear = CStr(rowCount)
    Exit Function

ErrHandler:
    ImportYear = "ImportYear: " & Err.Description
End Function

' CSV 1 つを T_明細 としてつなぐ。列の型は、同じフォルダの schema.ini で決まる。
' クエリを作る前の準備として、手で動かしてもよい
Public Sub LinkCsv(ByVal csvFolder As String, ByVal fileName As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    Dim oldTable As DAO.TableDef
    Dim hasOldLink As Boolean
    For Each oldTable In db.TableDefs
        If oldTable.Name = TABLE_DETAIL Then
            ' リンクではない本物の表なら、消すとデータが無くなる
            If oldTable.Connect = "" Then
                Err.Raise vbObjectError + 1, , TABLE_DETAIL & " はリンクではない表です。名前を変えてください。"
            End If
            hasOldLink = True
        End If
    Next
    If hasOldLink Then db.TableDefs.Delete TABLE_DETAIL

    Dim newTable As DAO.TableDef
    Set newTable = db.CreateTableDef(TABLE_DETAIL)
    newTable.Connect = "Text;HDR=YES;FMT=Delimited;DATABASE=" & csvFolder
    newTable.SourceTableName = fileName
    db.TableDefs.Append newTable
End Sub

Private Function CountDetail() As Long
    Dim counter As DAO.Recordset
    Set counter = CurrentDb.OpenRecordset("SELECT Count(*) FROM " & TABLE_DETAIL)
    CountDetail = counter.Fields(0).Value
    counter.Close
End Function

' 名前が prefix で始まるクエリを全部動かす。処理を増やすときはクエリを足すだけでよい
Private Sub RunYearQueries(ByVal prefix As String, ByVal yearName As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    Dim yearQuery As DAO.QueryDef
    Dim queryCount As Long
    For Each yearQuery In db.QueryDefs
        If Left(yearQuery.Name, Len(prefix)) = prefix Then
            yearQuery.Parameters(PARAMETER_YEAR).Value = yearName
            yearQuery.Execute dbFailOnError
            queryCount = queryCount + 1
        End If
    Next
    If queryCount = 0 Then
        Err.Raise vbObjectError + 2, , "名前が " & prefix & " で始まるクエリがありません。"
    End If
End Sub
