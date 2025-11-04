# CSVParser 機能仕様書

## 概要

CSVParserは、VBA（Visual Basic for Applications）でCSVファイルを読み取るためのクラスライブラリです。RFC4180に準拠した完全なCSVパーサーを提供し、Excel（Windows/Mac）などのOfficeアプリケーションで利用できます。

## 主要機能

### 1. RFC4180準拠のCSV解析

CSVParser は RFC4180（CSV形式の標準仕様）に完全準拠しており、以下の複雑なケースを正しく処理できます：

- **フィールド内カンマ**: ダブルクオートで囲まれたフィールド内のカンマは区切り文字として扱われません
  ```csv
  "Smith, John",25,Engineer
  ```

- **フィールド内改行**: ダブルクオートで囲まれたフィールド内の改行は保持されます
  ```csv
  "Address:
  123 Main St
  Tokyo",Japan
  ```

- **エスケープされたダブルクオート**: フィールド内のダブルクオートは2つ連続（`""`）でエスケープします
  ```csv
  "He said ""Hello""",greeting
  ```

### 2. クロスプラットフォーム対応

- **Windows VBA**: Excel for Windows、Access、その他のOfficeアプリケーション
- **Mac VBA**: Excel for Mac、その他のOfficeアプリケーション
- 両プラットフォームで同じコードが動作します

### 3. メモリ効率的な逐次読み込み

- ファイル全体をメモリに読み込まず、1レコードずつ処理
- 大容量のCSVファイルでもメモリオーバーフローを起こさない
- レコード数に制限なし（メモリの許す限り）

### 4. シンプルで直感的なAPI

```vba
Set Parser = New CSVParser
Parser.OpenFile "data.csv"
Do Until Parser.EndOfData
    Set Fields = Parser.ReadFields
    ' フィールドを処理
Loop
Parser.CloseFile
```

## アーキテクチャ

### 状態機械（State Machine）による解析

CSVParserは2つの解析モードを持つ状態機械として実装されています：

#### 通常モード（NormalModeInput）
- カンマ（`,`）をフィールド区切りとして認識
- 改行（CR/LF）をレコード区切りとして認識
- ダブルクオート（`"`）でクオートモードに遷移

#### クオートモード（QuoteModeInput）
- カンマや改行を通常の文字として扱う
- `""`（2連続ダブルクオート）を1つのダブルクオート文字として認識
- 閉じダブルクオートで通常モードに復帰

### 内部状態管理

| プロパティ | 型 | 説明 |
|----------|-----|------|
| `f` | Integer | ファイルハンドル |
| `Buffer` | String | 1文字バッファ |
| `QuoteMode` | Boolean | クオートモードフラグ |
| `CRMode` | Boolean | CR（キャリッジリターン）処理フラグ |
| `TokenOpen` | Boolean | トークン（フィールド）が開いているかのフラグ |
| `Token` | String | 現在構築中のフィールド |
| `Tokens` | Collection | 現在構築中のレコード（フィールドの集合） |
| `FileIsOpen` | Boolean | ファイルが開いているかのフラグ |
| `TokensBuffer` | Collection | 完成したレコードのバッファ |
| `LineClosed` | Boolean | レコードが完成したかのフラグ |

### 処理フロー

```
[ファイル] → [1文字読込] → [状態機械による解析]
                              ↓
                        [通常モード] ⇄ [クオートモード]
                              ↓
                        [フィールド確定] → [Token追加]
                              ↓
                        [レコード確定] → [Collection返却]
```

## API仕様

### メソッド

#### `OpenFile(Filename)`

CSVファイルを開き、読み取りの準備をします。

**パラメータ:**
- `Filename` (String): 開くCSVファイルのパス（相対パスまたは絶対パス）

**動作:**
- 既に開いているファイルがあれば自動的に閉じる
- 内部状態を初期化
- ファイルを読み取り専用モードで開く

**例:**
```vba
Parser.OpenFile "C:\Data\sales.csv"
Parser.OpenFile ThisWorkbook.Path & "\data.csv"
```

#### `ReadFields() As Collection`

1レコードを読み取り、フィールドのコレクションを返します。

**戻り値:**
- `Collection`: フィールドの文字列を格納したコレクション
- `Nothing`: ファイルが開いていない場合

**動作:**
- 1レコード分のデータを解析して返す
- 読み取り位置を次のレコードに進める
- ファイルの終端に達した場合、自動的にファイルを閉じる
- 空行は要素数1（空文字列）のコレクションとして返される

**例:**
```vba
Set Fields = Parser.ReadFields
For i = 1 To Fields.Count
    Debug.Print Fields(i)
Next i
```

#### `CloseFile()`

開いているCSVファイルを閉じます。

**動作:**
- ファイルハンドルを解放
- 内部状態をクリア
- ファイルが開いていない場合は何もしない

**例:**
```vba
Parser.CloseFile
```

### プロパティ

#### `EndOfData As Boolean` (読み取り専用)

ファイルに読み取り可能なデータが残っているかを示します。

**戻り値:**
- `True`: データが残っていない、またはファイルが閉じている
- `False`: データが残っている

**用途:**
- ループ処理の継続条件として使用

**例:**
```vba
Do Until Parser.EndOfData
    Set Fields = Parser.ReadFields
    ' 処理
Loop
```

## 使用パターン

### 基本的な使用例

```vba
Sub ReadCSV()
    Dim Parser As CSVParser
    Dim Fields As Collection
    Dim Field As Variant

    Set Parser = New CSVParser
    Parser.OpenFile "data.csv"

    Do Until Parser.EndOfData
        Set Fields = Parser.ReadFields
        For Each Field In Fields
            Debug.Print Field
        Next Field
    Loop

    Parser.CloseFile
End Sub
```

### ヘッダー行の処理

```vba
Sub ReadCSVWithHeader()
    Dim Parser As CSVParser
    Dim Headers As Collection
    Dim Fields As Collection

    Set Parser = New CSVParser
    Parser.OpenFile "data.csv"

    ' 1行目をヘッダーとして取得
    If Not Parser.EndOfData Then
        Set Headers = Parser.ReadFields
    End If

    ' データ行を処理
    Do Until Parser.EndOfData
        Set Fields = Parser.ReadFields
        ' Fieldsを処理
    Loop

    Parser.CloseFile
End Sub
```

### Excelシートへのインポート

```vba
Sub ImportToSheet()
    Dim Parser As CSVParser
    Dim Fields As Collection
    Dim Row As Long
    Dim Col As Long
    Dim ws As Worksheet

    Set ws = ActiveSheet
    Set Parser = New CSVParser
    Parser.OpenFile "data.csv"

    Row = 1
    Do Until Parser.EndOfData
        Set Fields = Parser.ReadFields
        For Col = 1 To Fields.Count
            ws.Cells(Row, Col).Value = Fields(Col)
        Next Col
        Row = Row + 1
    Loop

    Parser.CloseFile
End Sub
```

### エラーハンドリング付き

```vba
Sub ReadCSVWithErrorHandling()
    Dim Parser As CSVParser
    Dim Fields As Collection

    On Error GoTo ErrorHandler

    Set Parser = New CSVParser
    Parser.OpenFile "data.csv"

    Do Until Parser.EndOfData
        Set Fields = Parser.ReadFields
        ' 処理
    Loop

    Parser.CloseFile
    Exit Sub

ErrorHandler:
    If Not Parser Is Nothing Then
        Parser.CloseFile
    End If
    MsgBox "エラー: " & Err.Description, vbCritical
End Sub
```

### ファイル選択ダイアログの使用

```vba
Sub SelectAndReadCSV()
    Dim Filename As Variant
    Dim Parser As CSVParser
    Dim Fields As Collection

    ' ファイル選択ダイアログを表示
    Filename = Application.GetOpenFilename( _
        "CSV Files (*.csv), *.csv", , "CSVファイルを選択")

    If VarType(Filename) = vbBoolean Then
        ' キャンセルされた
        Exit Sub
    End If

    Set Parser = New CSVParser
    Parser.OpenFile Filename

    Do Until Parser.EndOfData
        Set Fields = Parser.ReadFields
        ' 処理
    Loop

    Parser.CloseFile
End Sub
```

## 技術詳細

### 改行コードの処理

CSVParserは以下の改行コードに対応しています：

- **CR (Carriage Return, `\r`, vbCr)**: Mac OS 9以前
- **LF (Line Feed, `\n`, vbLf)**: Unix/Linux/Mac OS X以降
- **CRLF (`\r\n`, vbCrLf)**: Windows

`CRMode`フラグを使用してCRLFを1つの改行として正しく認識します。

### 文字エンコーディング

VBAの`Input`関数を使用してファイルを読み込むため、サポートされる文字エンコーディングはVBAの環境依存です：

- **日本語版Excel (Windows)**: Shift_JIS
- **日本語版Excel (Mac)**: Shift_JIS
- その他の環境: システムのデフォルトエンコーディング

**注意**: UTF-8やUTF-16などのUnicodeエンコーディングは直接サポートされていません。

### メモリ効率

- ファイルを1文字ずつストリーミング処理
- 現在構築中のレコードのみメモリに保持
- 処理済みのレコードは即座に解放可能

### 空行の扱い

空行（連続する改行）は以下のように処理されます：
- 要素数1のCollectionとして返される
- 唯一の要素は空文字列（`""`）

```vba
' CSVファイル内容:
' field1,field2
'
' field3,field4

Set Fields = Parser.ReadFields  ' Collection: ("field1", "field2")
Set Fields = Parser.ReadFields  ' Collection: ("")
Set Fields = Parser.ReadFields  ' Collection: ("field3", "field4")
```

## 制限事項

### 1. 文字エンコーディング

- VBAの`Input`関数の制限により、文字エンコーディングは指定できません
- システムのデフォルトエンコーディングが使用されます
- UTF-8などのUnicodeファイルは正しく読み込めない場合があります

### 2. 読み取り専用

- CSVファイルの読み取りのみをサポート
- 書き込み・編集機能は提供していません

### 3. 書式情報の非保持

- すべてのフィールドは文字列として返されます
- 数値、日付などのデータ型は保持されません
- 必要に応じてアプリケーション側で型変換が必要です

### 4. 逐次アクセスのみ

- 前のレコードに戻る機能はありません
- 特定のレコード番号への直接アクセスはできません
- 再度読み込む場合は`CloseFile`してから`OpenFile`する必要があります

## ライセンス

MIT License - Copyright (c) 2011 Shinichi Nanbu

## バージョン情報

- クラスバージョン: 1.0
- RFC4180準拠
- Windows/Mac VBA対応
