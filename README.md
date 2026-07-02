# CSV整理ツール

`tkinter` で動くGUI付きのCSV整理ツールです。CSVを選んで、チェックボックスと並び替え設定を決めて、`プレビュー更新` を押すだけで整理結果を確認できます。元ファイルは直接上書きしません。

## 必要環境

- Windows / macOS / Linux
- Python 3.10 以上
- `tkinter` が使えるPython環境

## インストール

作業フォルダをこのディレクトリに合わせてから実行します。

```powershell
cd csv_cleaner_tool
python -m pip install -r requirements.txt
```

`python` コマンドが使えない環境では次でも構いません。

```bash
py -3 -m pip install -r requirements.txt
```

## 実行方法

```powershell
cd csv_cleaner_tool
python main.py
```

`python` が通らない場合:

```powershell
py -3 main.py
```

## 機能一覧

- CSVファイルを1つ選択して読み込み
- 文字コードを自動判定して読み込み
- 読み込んだCSVの元データ行数・列数を表示
- 現在の処理後データの行数・列数を表示
- 先頭50行を表形式でプレビュー表示
- 重複行の削除
- 完全に空の行の削除
- 文字列セルの前後空白削除
- 列名の前後空白削除
- 指定列で昇順 / 降順ソート
- GUI上のログ表示
- CSV保存
- Excel形式（`.xlsx`）保存
- 元ファイルの直接上書き防止
- GUI上で分かりやすいエラー表示

## 使い方

1. `CSV選択` を押して対象CSVを選びます。
2. 読み込みが成功すると、ファイルパス、文字コード、行数、列数が表示されます。
3. 必要な処理オプションを選びます。
4. 並び替えが必要なら列名と昇順 / 降順を設定します。
5. `プレビュー更新` を押して先頭50行を確認します。
6. 問題なければ `CSV保存` または `Excel保存` を押します。
7. `リセット` を押すと処理オプションを初期化して元データ表示に戻します。

## 処理順

処理は次の順で実行します。

1. 列名の前後空白削除
2. 文字列セルの前後空白削除
3. 完全に空の行を削除
4. 重複行を削除
5. 指定列で並び替え

この順にしている理由は単純です。空白を先に整理しないと、見た目だけ違う同一データを重複として正しく消せないからです。

## 保存時の仕様

- CSV保存は `utf-8-sig` で出力します。
- Excel保存は `.xlsx` で出力します。
- 元のCSVファイルと同じパスには保存できません。

## サンプルCSV

`sample_files/sample_staff_sales.csv` を使って動作確認できます。

## よくある原因

- `ModuleNotFoundError` が出る
  - `python -m pip install -r requirements.txt` を実行してください。
- 文字化けする
  - 自動判定が外れるケースがあります。その場合は元CSV自体の文字コードが特殊です。一般的なCSVなら `utf-8` か `cp932` で再保存してから使う方が早いです。
- Linuxで `tkinter` がない
  - Debian / Ubuntu 系なら `sudo apt-get install python3-tk` を追加してください。
- Excel保存に失敗する
  - `openpyxl` が未導入の可能性があります。`requirements.txt` の再インストールを実行してください。
