# 計画PL作成ツール

科目ごとの月次計画値（CSV）から、計画損益計算書（計画PL）を
月次・年間合計付きで自動集計し、CSVとExcel(.xlsx)に出力するツールです。
Python標準ライブラリのみで動作します（追加インストール不要）。

## 使い方

```
python3 create_plan_pl.py 入力CSV [-o 出力ファイル名(拡張子なし)] [--months 4月,5月,...]
```

例:

```
python3 create_plan_pl.py templates/plan_items_template.csv -o output/plan_pl_2026
```

`output/plan_pl_2026.csv` と `output/plan_pl_2026.xlsx` が生成されます。

## 入力CSVの形式

`templates/plan_items_template.csv` を参考にしてください。列構成は以下の通りです。

| 列名 | 内容 |
|---|---|
| category | 科目区分（下表参照） |
| item_name | 科目名（自由記述） |
| 4月〜3月 | 各月の金額（会計年度は4月始まりが既定。`--months`で変更可） |

### category の指定値

| category | 表示区分 |
|---|---|
| revenue | 売上高 |
| cogs | 売上原価 |
| sga | 販売費及び一般管理費 |
| non_operating_income | 営業外収益 |
| non_operating_expense | 営業外費用 |
| extraordinary_income | 特別利益 |
| extraordinary_loss | 特別損失 |
| tax | 法人税等 |

## 自動計算される項目

- 売上総利益 = 売上高 − 売上原価
- 営業利益 = 売上総利益 − 販管費
- 経常利益 = 営業利益 + 営業外収益 − 営業外費用
- 税引前当期純利益 = 経常利益 + 特別利益 − 特別損失
- 当期純利益 = 税引前当期純利益 − 法人税等

科目はテンプレートに自由に行を追加・削除して調整できます。
