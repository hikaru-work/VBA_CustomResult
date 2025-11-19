Attribute VB_Name = "ResultModule"
Option Explicit

' Result型の実装
' Rust風のResult<T, E>を再現

' Result型のクラス
Public Type Result
    IsOk As Boolean
    ResultValue As Variant
    ErrorValue As Variant
End Type

' Ok値を作成
Public Function Ok(ByVal Value As Variant) As Result
    Dim r As Result
    r.IsOk = True
    If IsObject(Value) Then
        Set r.ResultValue = Value
    Else
        r.ResultValue = Value
    End If
    Ok = r
End Function

' Err値を作成
Public Function ResultErr(ByVal ErrorValue As Variant) As Result
    Dim r As Result
    r.IsOk = False
    If IsObject(ErrorValue) Then
        Set r.ErrorValue = ErrorValue
    Else
        r.ErrorValue = ErrorValue
    End If
    ResultErr = r
End Function

' Okかどうかをチェック
Public Function IsOk(ByRef r As Result) As Boolean
    IsOk = r.IsOk
End Function

' Errかどうかをチェック
Public Function IsErr(ByRef r As Result) As Boolean
    IsErr = Not r.IsOk
End Function

' Unwrap: Ok値を取得（Errの場合はエラー）
Public Function Unwrap(ByRef r As Result) As Variant
    If Not r.IsOk Then
        Err.Raise vbObjectError + 1000, "Result.Unwrap", "Unwrapに失敗: " & CStr(r.ErrorValue)
    End If
    
    If IsObject(r.ResultValue) Then
        Set Unwrap = r.ResultValue
    Else
        Unwrap = r.ResultValue
    End If
End Function

' UnwrapOr: Ok値を取得、Errの場合はデフォルト値を返す
Public Function UnwrapOr(ByRef r As Result, ByVal DefaultValue As Variant) As Variant
    If r.IsOk Then
        If IsObject(r.ResultValue) Then
            Set UnwrapOr = r.ResultValue
        Else
            UnwrapOr = r.ResultValue
        End If
    Else
        If IsObject(DefaultValue) Then
            Set UnwrapOr = DefaultValue
        Else
            UnwrapOr = DefaultValue
        End If
    End If
End Function

' UnwrapErr: Err値を取得（Okの場合はエラー）
Public Function UnwrapErr(ByRef r As Result) As Variant
    If r.IsOk Then
        Err.Raise vbObjectError + 1001, "Result.UnwrapErr", "UnwrapErrに失敗: Ok値です"
    End If
    
    If IsObject(r.ErrorValue) Then
        Set UnwrapErr = r.ErrorValue
    Else
        UnwrapErr = r.ErrorValue
    End If
End Function

' Transform: Ok値を変換（Errの場合はそのまま）
' 注: VBAには関数ポインタがないため、この関数は参考実装です
' 実際の使用では、各ケースで明示的に変換処理を記述することを推奨
Public Function Transform(ByRef r As Result, ByVal TransformFunc As String) As Result
    If Not r.IsOk Then
        Transform = r
        Exit Function
    End If
    
    ' TransformFuncは関数名の文字列として渡される
    ' VBAの制限により、実際の関数呼び出しは困難
    ' このため、実用的には使用せず、明示的な変換を推奨
    Transform = r ' 簡易実装
End Function

' 使用例を示すテスト関数
Public Sub TestResult()
    Dim result1 As Result
    Dim result2 As Result
    Dim result3 As Result
    
    ' Ok値の作成
    result1 = Ok(42)
    Debug.Print "result1 IsOk: " & IsOk(result1) ' True
    Debug.Print "result1 Value: " & Unwrap(result1) ' 42
    
    ' Err値の作成
    result2 = ResultErr("エラーが発生しました")
    Debug.Print "result2 IsErr: " & IsErr(result2) ' True
    Debug.Print "result2 Error: " & UnwrapErr(result2) ' エラーが発生しました
    
    ' UnwrapOrの使用
    Debug.Print "result2 with default: " & UnwrapOr(result2, -1) ' -1
    
    ' 実践的な例: 割り算関数
    result3 = Divide(10, 2)
    If IsOk(result3) Then
        Debug.Print "10 / 2 = " & Unwrap(result3) ' 5
    End If
    
    result3 = Divide(10, 0)
    If IsErr(result3) Then
        Debug.Print "エラー: " & UnwrapErr(result3) ' ゼロ除算エラー
    End If
End Sub

' 実践的な例: 割り算関数
Public Function Divide(ByVal a As Double, ByVal b As Double) As Result
    If b = 0 Then
        Divide = ResultErr("ゼロ除算エラー")
    Else
        Divide = Ok(a / b)
    End If
End Function

' ファイル読み込みの例
Public Function ReadFile(ByVal FilePath As String) As Result
    On Error GoTo ErrorHandler
    
    Dim fso As Object
    Dim file As Object
    Dim content As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FileExists(FilePath) Then
        ReadFile = ResultErr("ファイルが存在しません: " & FilePath)
        Exit Function
    End If
    
    Set file = fso.OpenTextFile(FilePath, 1) ' 1 = ForReading
    content = file.ReadAll
    file.Close
    
    ReadFile = Ok(content)
    Exit Function
    
ErrorHandler:
    ReadFile = ResultErr("ファイル読み込みエラー: " & Err.Description)
End Function

' データ検証の例
Public Function ValidateAge(ByVal age As Integer) As Result
    If age < 0 Then
        ValidateAge = ResultErr("年齢は0以上である必要があります")
    ElseIf age > 150 Then
        ValidateAge = ResultErr("年齢が現実的ではありません")
    Else
        ValidateAge = Ok(age)
    End If
End Function

' 連鎖的な処理の例
Public Function ProcessUser(ByVal name As String, ByVal age As Integer) As Result
    ' 年齢の検証
    Dim ageResult As Result
    ageResult = ValidateAge(age)
    
    If IsErr(ageResult) Then
        ProcessUser = ageResult
        Exit Function
    End If
    
    ' 名前の検証
    If Len(name) = 0 Then
        ProcessUser = ResultErr("名前が空です")
        Exit Function
    End If
    
    ' すべての検証が成功
    ProcessUser = Ok("ユーザー登録成功: " & name & " (" & age & "歳)")
End Function

' 値の変換例（Transform関数を使わない実用的なパターン）
Public Function DoubleValue(ByVal input As Integer) As Result
    Dim result As Result
    result = ValidateAge(input)
    
    ' Okの場合のみ値を変換
    If IsOk(result) Then
        Dim doubled As Integer
        doubled = Unwrap(result) * 2
        DoubleValue = Ok(doubled)
    Else
        ' Errの場合はそのまま返す
        DoubleValue = result
    End If
End Function

' チェーン処理の実践例
Public Function ParseAndValidateAge(ByVal ageStr As String) As Result
    ' 文字列を数値に変換
    If Not IsNumeric(ageStr) Then
        ParseAndValidateAge = ResultErr("数値ではありません: " & ageStr)
        Exit Function
    End If
    
    Dim ageValue As Integer
    ageValue = CInt(ageStr)
    
    ' 検証を実行
    ParseAndValidateAge = ValidateAge(ageValue)
End Function
