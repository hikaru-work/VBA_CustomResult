Attribute VB_Name = "ResultExample"
Option Explicit

' Result型の使用例
' このモジュールは Result.bas をインポート後に使用してください

' ===========================================
' 基本的な使い方
' ===========================================

Sub Example01_BasicUsage()
    Debug.Print "=== 基本的な使い方 ==="
    
    Dim result As Result
    
    ' Ok値の作成と取得
    result = Ok(100)
    If IsOk(result) Then
        Debug.Print "成功: " & Unwrap(result)  ' 出力: 成功: 100
    End If
    
    ' Err値の作成と取得
    result = ResultErr("何かエラーが発生しました")
    If IsErr(result) Then
        Debug.Print "エラー: " & UnwrapErr(result)  ' 出力: エラー: 何かエラーが発生しました
    End If
    
    ' UnwrapOrでデフォルト値を使用
    Debug.Print "デフォルト値: " & UnwrapOr(result, -1)  ' 出力: デフォルト値: -1
End Sub

' ===========================================
' 割り算の例
' ===========================================

Sub Example02_Division()
    Debug.Print vbNewLine & "=== 割り算の例 ==="
    
    Dim result As Result
    
    ' 正常な割り算
    result = Divide(10, 2)
    If IsOk(result) Then
        Debug.Print "10 ÷ 2 = " & Unwrap(result)  ' 出力: 10 ÷ 2 = 5
    End If
    
    ' ゼロ除算
    result = Divide(10, 0)
    If IsErr(result) Then
        Debug.Print "エラー: " & UnwrapErr(result)  ' 出力: エラー: ゼロ除算エラー
        Debug.Print "デフォルト値を使用: " & UnwrapOr(result, 0)  ' 出力: デフォルト値を使用: 0
    End If
End Sub

' ===========================================
' 年齢検証の例
' ===========================================

Sub Example03_AgeValidation()
    Debug.Print vbNewLine & "=== 年齢検証の例 ==="
    
    Dim result As Result
    
    ' 正常な年齢
    result = ValidateAge(25)
    If IsOk(result) Then
        Debug.Print "有効な年齢: " & Unwrap(result) & "歳"  ' 出力: 有効な年齢: 25歳
    End If
    
    ' 負の年齢
    result = ValidateAge(-5)
    If IsErr(result) Then
        Debug.Print "検証エラー: " & UnwrapErr(result)  ' 出力: 検証エラー: 年齢は0以上である必要があります
    End If
    
    ' 非現実的な年齢
    result = ValidateAge(200)
    If IsErr(result) Then
        Debug.Print "検証エラー: " & UnwrapErr(result)  ' 出力: 検証エラー: 年齢が現実的ではありません
    End If
End Sub

' ===========================================
' ユーザー登録の例（複数の検証）
' ===========================================

Sub Example04_UserRegistration()
    Debug.Print vbNewLine & "=== ユーザー登録の例 ==="
    
    Dim result As Result
    
    ' 成功パターン
    result = ProcessUser("山田太郎", 30)
    If IsOk(result) Then
        Debug.Print Unwrap(result)  ' 出力: ユーザー登録成功: 山田太郎 (30歳)
    End If
    
    ' 名前が空のパターン
    result = ProcessUser("", 25)
    If IsErr(result) Then
        Debug.Print "登録失敗: " & UnwrapErr(result)  ' 出力: 登録失敗: 名前が空です
    End If
    
    ' 年齢が無効なパターン
    result = ProcessUser("佐藤花子", -10)
    If IsErr(result) Then
        Debug.Print "登録失敗: " & UnwrapErr(result)  ' 出力: 登録失敗: 年齢は0以上である必要があります
    End If
End Sub

' ===========================================
' 文字列から年齢を解析する例
' ===========================================

Sub Example05_ParseAge()
    Debug.Print vbNewLine & "=== 文字列解析の例 ==="
    
    Dim result As Result
    
    ' 正常な数値文字列
    result = ParseAndValidateAge("25")
    If IsOk(result) Then
        Debug.Print "解析成功: " & Unwrap(result) & "歳"  ' 出力: 解析成功: 25歳
    End If
    
    ' 数値でない文字列
    result = ParseAndValidateAge("abc")
    If IsErr(result) Then
        Debug.Print "解析エラー: " & UnwrapErr(result)  ' 出力: 解析エラー: 数値ではありません: abc
    End If
    
    ' 数値だが無効な値
    result = ParseAndValidateAge("-5")
    If IsErr(result) Then
        Debug.Print "検証エラー: " & UnwrapErr(result)  ' 出力: 検証エラー: 年齢は0以上である必要があります
    End If
End Sub

' ===========================================
' 値の変換例
' ===========================================

Sub Example06_Transform()
    Debug.Print vbNewLine & "=== 値の変換例 ==="
    
    Dim result As Result
    
    ' 正常な値を2倍にする
    result = DoubleValue(10)
    If IsOk(result) Then
        Debug.Print "2倍の値: " & Unwrap(result)  ' 出力: 2倍の値: 20
    End If
    
    ' 無効な値の場合
    result = DoubleValue(-5)
    If IsErr(result) Then
        Debug.Print "変換エラー: " & UnwrapErr(result)  ' 出力: 変換エラー: 年齢は0以上である必要があります
    End If
End Sub

' ===========================================
' エラーハンドリングのパターン
' ===========================================

Sub Example07_ErrorHandling()
    Debug.Print vbNewLine & "=== エラーハンドリングのパターン ==="
    
    Dim result As Result
    result = Divide(10, 0)
    
    ' パターン1: If文で分岐
    If IsOk(result) Then
        Debug.Print "結果: " & Unwrap(result)
    Else
        Debug.Print "エラー発生: " & UnwrapErr(result)
    End If
    
    ' パターン2: UnwrapOrでデフォルト値
    Dim value As Double
    value = UnwrapOr(result, 0)
    Debug.Print "値（デフォルト使用）: " & value
    
    ' パターン3: Select Caseで処理
    Select Case IsOk(result)
        Case True
            Debug.Print "成功処理"
        Case False
            Debug.Print "失敗処理: " & UnwrapErr(result)
    End Select
End Sub

' ===========================================
' 実践的な例: Excelセルの値を取得して処理
' ===========================================

Function GetCellValueAsInteger(ByVal cellAddress As String) As Result
    On Error GoTo ErrorHandler
    
    Dim cellValue As Variant
    cellValue = Range(cellAddress).Value
    
    ' 空セル
    If IsEmpty(cellValue) Then
        GetCellValueAsInteger = ResultErr("セル " & cellAddress & " が空です")
        Exit Function
    End If
    
    ' 数値でない
    If Not IsNumeric(cellValue) Then
        GetCellValueAsInteger = ResultErr("セル " & cellAddress & " は数値ではありません: " & cellValue)
        Exit Function
    End If
    
    GetCellValueAsInteger = Ok(CInt(cellValue))
    Exit Function
    
ErrorHandler:
    GetCellValueAsInteger = ResultErr("セル読み込みエラー: " & Err.Description)
End Function

Sub Example08_ExcelIntegration()
    Debug.Print vbNewLine & "=== Excel連携の例 ==="
    
    ' 事前にA1セルに数値を入れておく
    Range("A1").Value = 42
    Range("A2").Value = "abc"
    Range("A3").Clear
    
    Dim result As Result
    
    ' 正常なセル
    result = GetCellValueAsInteger("A1")
    If IsOk(result) Then
        Debug.Print "A1の値: " & Unwrap(result)  ' 出力: A1の値: 42
    End If
    
    ' 数値でないセル
    result = GetCellValueAsInteger("A2")
    If IsErr(result) Then
        Debug.Print "エラー: " & UnwrapErr(result)  ' 出力: エラー: セル A2 は数値ではありません: abc
    End If
    
    ' 空のセル
    result = GetCellValueAsInteger("A3")
    If IsErr(result) Then
        Debug.Print "エラー: " & UnwrapErr(result)  ' 出力: エラー: セル A3 が空です
    End If
End Sub

' ===========================================
' 連鎖的な処理の例
' ===========================================

Function CalculateDiscount(ByVal age As Integer, ByVal price As Double) As Result
    ' 年齢を検証
    Dim ageResult As Result
    ageResult = ValidateAge(age)
    
    If IsErr(ageResult) Then
        CalculateDiscount = ageResult
        Exit Function
    End If
    
    ' 年齢に応じた割引を計算
    Dim discount As Double
    If age < 18 Then
        discount = 0.5  ' 50%割引
    ElseIf age >= 65 Then
        discount = 0.3  ' 30%割引
    Else
        discount = 0  ' 割引なし
    End If
    
    Dim finalPrice As Double
    finalPrice = price * (1 - discount)
    
    CalculateDiscount = Ok(finalPrice)
End Function

Sub Example09_ChainedOperations()
    Debug.Print vbNewLine & "=== 連鎖処理の例 ==="
    
    Dim result As Result
    
    ' 子供料金
    result = CalculateDiscount(10, 1000)
    If IsOk(result) Then
        Debug.Print "10歳の料金: " & Unwrap(result) & "円"  ' 出力: 10歳の料金: 500円
    End If
    
    ' 大人料金
    result = CalculateDiscount(30, 1000)
    If IsOk(result) Then
        Debug.Print "30歳の料金: " & Unwrap(result) & "円"  ' 出力: 30歳の料金: 1000円
    End If
    
    ' シニア料金
    result = CalculateDiscount(70, 1000)
    If IsOk(result) Then
        Debug.Print "70歳の料金: " & Unwrap(result) & "円"  ' 出力: 70歳の料金: 700円
    End If
    
    ' 無効な年齢
    result = CalculateDiscount(-5, 1000)
    If IsErr(result) Then
        Debug.Print "計算エラー: " & UnwrapErr(result)  ' 出力: 計算エラー: 年齢は0以上である必要があります
    End If
End Sub

' ===========================================
' すべての例を実行
' ===========================================

Sub RunAllExamples()
    Example01_BasicUsage
    Example02_Division
    Example03_AgeValidation
    Example04_UserRegistration
    Example05_ParseAge
    Example06_Transform
    Example07_ErrorHandling
    Example08_ExcelIntegration
    Example09_ChainedOperations
    
    Debug.Print vbNewLine & "=== すべての例の実行完了 ==="
End Sub
