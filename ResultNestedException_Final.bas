Attribute VB_Name = "ResultNestedException"
Option Explicit

' ネストされたサブルーチンでの例外ハンドリング例
' Result型を使った階層的なエラー伝播パターン

' ===========================================
' パターン1: 早期リターンパターン（推奨）
' ===========================================

' 最下層: データベースアクセス（仮想）
Private Function FetchUserFromDB(ByVal userId As Long) As Result
    On Error GoTo ErrorHandler
    
    ' 実際のDB処理の代わりにシミュレーション
    If userId <= 0 Then
        FetchUserFromDB = ResultErr("無効なユーザーID: " & userId)
        Exit Function
    End If
    
    If userId = 999 Then
        ' 存在しないユーザー
        FetchUserFromDB = ResultErr("ユーザーが見つかりません: ID=" & userId)
        Exit Function
    End If
    
    ' 正常時はユーザー名を返す（簡略化）
    FetchUserFromDB = Ok("ユーザー" & userId)
    Exit Function
    
ErrorHandler:
    FetchUserFromDB = ResultErr("DB接続エラー: " & Err.Description)
End Function

' 中間層: ユーザー情報の検証
Private Function ValidateUser(ByVal userId As Long) As Result
    On Error GoTo ErrorHandler  ' 重要: 予期しないエラーをキャッチ
    
    ' 下層の関数を呼び出し
    Dim dbResult As Result
    dbResult = FetchUserFromDB(userId)
    
    ' エラーが発生した場合は即座に返す（早期リターン）
    If IsErr(dbResult) Then
        ValidateUser = dbResult
        Exit Function
    End If
    
    ' 正常時は追加の検証を実施
    Dim userName As String
    userName = Unwrap(dbResult)
    
    If Len(userName) < 3 Then
        ValidateUser = ResultErr("ユーザー名が短すぎます: " & userName)
        Exit Function
    End If
    
    ValidateUser = Ok(userName)
    Exit Function
    
ErrorHandler:
    ValidateUser = ResultErr("ValidateUser内で予期しないエラー: " & Err.Description)
End Function

' 最上層: ビジネスロジック
Public Function ProcessUserOrder(ByVal userId As Long, ByVal amount As Double) As Result
    On Error GoTo ErrorHandler  ' 重要: 予期しないエラーをキャッチ
    
    ' ユーザー検証
    Dim userResult As Result
    userResult = ValidateUser(userId)
    
    ' エラーをチェック
    If IsErr(userResult) Then
        ' エラーメッセージを追加して返す
        ProcessUserOrder = ResultErr("注文処理失敗: " & UnwrapErr(userResult))
        Exit Function
    End If
    
    ' 金額の検証
    If amount <= 0 Then
        ProcessUserOrder = ResultErr("注文処理失敗: 無効な金額 " & amount)
        Exit Function
    End If
    
    ' すべての検証が成功
    Dim userName As String
    userName = Unwrap(userResult)
    ProcessUserOrder = Ok(userName & "の注文(" & amount & "円)を受け付けました")
    Exit Function
    
ErrorHandler:
    ProcessUserOrder = ResultErr("ProcessUserOrder内で予期しないエラー: " & Err.Description)
End Function

' 呼び出し例
Sub Example01_EarlyReturn()
    Debug.Print "=== パターン1: 早期リターン ==="
    
    Dim result As Result
    
    ' 成功ケース
    result = ProcessUserOrder(1, 1000)
    If IsOk(result) Then
        Debug.Print "成功: " & Unwrap(result)
    Else
        Debug.Print "失敗: " & UnwrapErr(result)
    End If
    
    ' 無効なユーザーID
    result = ProcessUserOrder(-1, 1000)
    If IsErr(result) Then
        Debug.Print "失敗: " & UnwrapErr(result)
        ' 出力: 失敗: 注文処理失敗: 無効なユーザーID: -1
    End If
    
    ' 存在しないユーザー
    result = ProcessUserOrder(999, 1000)
    If IsErr(result) Then
        Debug.Print "失敗: " & UnwrapErr(result)
        ' 出力: 失敗: 注文処理失敗: ユーザーが見つかりません: ID=999
    End If
    
    ' 無効な金額
    result = ProcessUserOrder(1, -500)
    If IsErr(result) Then
        Debug.Print "失敗: " & UnwrapErr(result)
        ' 出力: 失敗: 注文処理失敗: 無効な金額 -500
    End If
End Sub

' ===========================================
' パターン2: エラー情報を累積させるパターン
' ===========================================

' エラーコンテキストを追加する関数
Private Function AddContext(ByRef r As Result, ByVal context As String) As Result
    If IsErr(r) Then
        AddContext = ResultErr(context & " -> " & UnwrapErr(r))
    Else
        AddContext = r
    End If
End Function

' 多段階処理の例
Private Function Step1_ReadConfig() As Result
    On Error GoTo ErrorHandler
    
    ' 設定ファイル読み込み（シミュレーション）
    Dim configExists As Boolean
    configExists = False  ' 意図的に失敗させる
    
    If Not configExists Then
        Step1_ReadConfig = ResultErr("設定ファイルが見つかりません")
        Exit Function
    End If
    
    Step1_ReadConfig = Ok("config.ini")
    Exit Function
    
ErrorHandler:
    Step1_ReadConfig = ResultErr("ReadConfig内でエラー: " & Err.Description)
End Function

Private Function Step2_ParseConfig(ByVal configFile As String) As Result
    On Error GoTo ErrorHandler
    
    ' 設定解析（前のステップの結果を使用）
    If configFile = "" Then
        Step2_ParseConfig = ResultErr("設定ファイル名が空です")
        Exit Function
    End If
    
    Step2_ParseConfig = Ok("設定データ")
    Exit Function
    
ErrorHandler:
    Step2_ParseConfig = ResultErr("ParseConfig内でエラー: " & Err.Description)
End Function

Private Function Step3_ValidateConfig(ByVal configData As String) As Result
    On Error GoTo ErrorHandler
    
    ' 設定検証
    If Len(configData) < 5 Then
        Step3_ValidateConfig = ResultErr("設定データが不正です")
        Exit Function
    End If
    
    Step3_ValidateConfig = Ok("検証済み設定")
    Exit Function
    
ErrorHandler:
    Step3_ValidateConfig = ResultErr("ValidateConfig内でエラー: " & Err.Description)
End Function

Public Function InitializeSystem() As Result
    On Error GoTo ErrorHandler
    
    Dim result As Result
    
    ' Step 1
    result = Step1_ReadConfig()
    result = AddContext(result, "Step1(ReadConfig)")
    If IsErr(result) Then
        InitializeSystem = result
        Exit Function
    End If
    
    ' Step 2
    Dim configFile As String
    configFile = Unwrap(result)
    result = Step2_ParseConfig(configFile)
    result = AddContext(result, "Step2(ParseConfig)")
    If IsErr(result) Then
        InitializeSystem = result
        Exit Function
    End If
    
    ' Step 3
    Dim configData As String
    configData = Unwrap(result)
    result = Step3_ValidateConfig(configData)
    result = AddContext(result, "Step3(ValidateConfig)")
    If IsErr(result) Then
        InitializeSystem = result
        Exit Function
    End If
    
    InitializeSystem = Ok("システム初期化完了")
    Exit Function
    
ErrorHandler:
    InitializeSystem = ResultErr("InitializeSystem内でエラー: " & Err.Description)
End Function

Sub Example02_ErrorContext()
    Debug.Print vbNewLine & "=== パターン2: エラーコンテキスト累積 ==="
    
    Dim result As Result
    result = InitializeSystem()
    
    If IsErr(result) Then
        Debug.Print "初期化失敗: " & UnwrapErr(result)
        ' 出力: 初期化失敗: Step1(ReadConfig) -> 設定ファイルが見つかりません
    Else
        Debug.Print "成功: " & Unwrap(result)
    End If
End Sub

' ===========================================
' パターン3: Try-Catch風のヘルパー関数
' ===========================================

' Result型を返す関数を実行し、エラー時の処理を実行
Public Sub TryExecute(ByRef result As Result, _
                     Optional ByVal onSuccess As String = "", _
                     Optional ByVal onError As String = "")
    If IsOk(result) Then
        If onSuccess <> "" Then
            Debug.Print onSuccess & ": " & Unwrap(result)
        End If
    Else
        If onError <> "" Then
            Debug.Print onError & ": " & UnwrapErr(result)
        End If
    End If
End Sub

Sub Example03_TryCatchStyle()
    Debug.Print vbNewLine & "=== パターン3: Try-Catch風 ==="
    
    Dim result As Result
    
    result = ProcessUserOrder(1, 1000)
    TryExecute result, "注文成功", "注文失敗"
    
    result = ProcessUserOrder(999, 1000)
    TryExecute result, "注文成功", "注文失敗"
End Sub

' ===========================================
' パターン4: 複数の処理を順次実行（モナド風）
' ===========================================

Public Function Chain(ByRef r As Result, ByVal nextFunc As String, ByVal param As Variant) As Result
    ' エラーの場合はそのまま返す
    If IsErr(r) Then
        Chain = r
        Exit Function
    End If
    
    ' 成功の場合は次の処理を実行
    ' 注: VBAには関数ポインタがないため、実装は限定的
    Chain = r
End Function

' 実用的な連鎖処理の例
Private Function FetchData(ByVal id As Long) As Result
    On Error GoTo ErrorHandler
    
    If id <= 0 Then
        FetchData = ResultErr("無効なID")
        Exit Function
    End If
    FetchData = Ok(id * 10)  ' データ取得のシミュレーション
    Exit Function
    
ErrorHandler:
    FetchData = ResultErr("FetchData内でエラー: " & Err.Description)
End Function

Private Function ProcessData(ByVal data As Long) As Result
    On Error GoTo ErrorHandler
    
    If data > 100 Then
        ProcessData = ResultErr("データが大きすぎます: " & data)
        Exit Function
    End If
    ProcessData = Ok(data * 2)  ' データ処理
    Exit Function
    
ErrorHandler:
    ProcessData = ResultErr("ProcessData内でエラー: " & Err.Description)
End Function

Private Function SaveData(ByVal data As Long) As Result
    On Error GoTo ErrorHandler
    
    ' 保存処理のシミュレーション
    SaveData = Ok("保存完了: " & data)
    Exit Function
    
ErrorHandler:
    SaveData = ResultErr("SaveData内でエラー: " & Err.Description)
End Function

Public Function DataPipeline(ByVal id As Long) As Result
    On Error GoTo ErrorHandler
    
    Dim result As Result
    
    ' Fetch -> Process -> Save の順次処理
    result = FetchData(id)
    If IsErr(result) Then
        DataPipeline = ResultErr("Fetch failed: " & UnwrapErr(result))
        Exit Function
    End If
    
    Dim fetchedData As Long
    fetchedData = Unwrap(result)
    
    result = ProcessData(fetchedData)
    If IsErr(result) Then
        DataPipeline = ResultErr("Process failed: " & UnwrapErr(result))
        Exit Function
    End If
    
    Dim processedData As Long
    processedData = Unwrap(result)
    
    result = SaveData(processedData)
    If IsErr(result) Then
        DataPipeline = ResultErr("Save failed: " & UnwrapErr(result))
        Exit Function
    End If
    
    DataPipeline = result
    Exit Function
    
ErrorHandler:
    DataPipeline = ResultErr("DataPipeline内でエラー: " & Err.Description)
End Function

Sub Example04_Pipeline()
    Debug.Print vbNewLine & "=== パターン4: パイプライン処理 ==="
    
    Dim result As Result
    
    ' 成功ケース
    result = DataPipeline(5)
    If IsOk(result) Then
        Debug.Print "パイプライン成功: " & Unwrap(result)
        ' 出力: パイプライン成功: 保存完了: 100
    End If
    
    ' 中間で失敗するケース
    result = DataPipeline(15)
    If IsErr(result) Then
        Debug.Print "パイプライン失敗: " & UnwrapErr(result)
        ' 出力: パイプライン失敗: Process failed: データが大きすぎます: 150
    End If
    
    ' 最初で失敗するケース
    result = DataPipeline(-1)
    If IsErr(result) Then
        Debug.Print "パイプライン失敗: " & UnwrapErr(result)
        ' 出力: パイプライン失敗: Fetch failed: 無効なID
    End If
End Sub

' ===========================================
' パターン5: ロールバック処理を含む例
' ===========================================

Private Function BeginTransaction() As Result
    On Error GoTo ErrorHandler
    
    Debug.Print "  [Transaction] 開始"
    BeginTransaction = Ok("Transaction-001")
    Exit Function
    
ErrorHandler:
    BeginTransaction = ResultErr("BeginTransaction内でエラー: " & Err.Description)
End Function

Private Function CommitTransaction(ByVal transactionId As String) As Result
    On Error GoTo ErrorHandler
    
    Debug.Print "  [Transaction] コミット: " & transactionId
    CommitTransaction = Ok("Committed")
    Exit Function
    
ErrorHandler:
    CommitTransaction = ResultErr("CommitTransaction内でエラー: " & Err.Description)
End Function

Private Sub RollbackTransaction(ByVal transactionId As String)
    Debug.Print "  [Transaction] ロールバック: " & transactionId
End Sub

Public Function TransactionalProcess(ByVal userId As Long, ByVal amount As Double) As Result
    On Error GoTo ErrorHandler
    
    Dim transResult As Result
    Dim transId As String
    
    ' トランザクション開始
    transResult = BeginTransaction()
    If IsErr(transResult) Then
        TransactionalProcess = transResult
        Exit Function
    End If
    transId = Unwrap(transResult)
    
    ' ユーザー検証
    Dim userResult As Result
    userResult = ValidateUser(userId)
    If IsErr(userResult) Then
        RollbackTransaction transId
        TransactionalProcess = ResultErr("検証失敗: " & UnwrapErr(userResult))
        Exit Function
    End If
    
    ' 金額チェック
    If amount <= 0 Then
        RollbackTransaction transId
        TransactionalProcess = ResultErr("無効な金額: " & amount)
        Exit Function
    End If
    
    ' コミット
    Dim commitResult As Result
    commitResult = CommitTransaction(transId)
    If IsErr(commitResult) Then
        RollbackTransaction transId
        TransactionalProcess = commitResult
        Exit Function
    End If
    
    TransactionalProcess = Ok("処理完了: " & Unwrap(userResult) & ", " & amount & "円")
    Exit Function
    
ErrorHandler:
    ' エラー時は必ずロールバック
    If transId <> "" Then RollbackTransaction transId
    TransactionalProcess = ResultErr("TransactionalProcess内でエラー: " & Err.Description)
End Function

Sub Example05_Transactional()
    Debug.Print vbNewLine & "=== パターン5: トランザクション処理 ==="
    
    Dim result As Result
    
    Debug.Print "--- 成功ケース ---"
    result = TransactionalProcess(1, 1000)
    If IsOk(result) Then
        Debug.Print "結果: " & Unwrap(result)
    End If
    
    Debug.Print vbNewLine & "--- 失敗ケース（ロールバック発生） ---"
    result = TransactionalProcess(999, 1000)
    If IsErr(result) Then
        Debug.Print "結果: " & UnwrapErr(result)
    End If
End Sub

' ===========================================
' すべての例を実行
' ===========================================

Sub RunAllNestedExamples()
    Example01_EarlyReturn
    Example02_ErrorContext
    Example03_TryCatchStyle
    Example04_Pipeline
    Example05_Transactional
    
    Debug.Print vbNewLine & "=== すべてのネスト例の実行完了 ==="
End Sub
