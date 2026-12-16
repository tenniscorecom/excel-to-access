-- Access の「クエリデザイン」→「SQL ビュー」に 1 つずつ貼って、見出しの名前で保存する。
-- 列の名前（支店・金額）は見本なので、実際の列に直す。

-- ■ 結果をためる表（貼って 1 回実行するだけ。保存しない）
CREATE TABLE T_集計 (年度 TEXT(50), 支店 TEXT(255), 件数 LONG, 金額合計 CURRENCY);

-- ■ QA_年度削除_集計（同じ年度をやり直す前に、古い結果を消す）
PARAMETERS 対象年度 Text ( 255 );
DELETE FROM T_集計 WHERE 年度 = [対象年度];

-- ■ QA_年度追加_集計（T_明細 = 年度の CSV。列は全部文字なので、計算する列は CCur や CDate で変換する）
PARAMETERS 対象年度 Text ( 255 );
INSERT INTO T_集計 (年度, 支店, 件数, 金額合計)
SELECT [対象年度], 支店, Count(*), Sum(IIf(金額 Is Null, 0, CCur(金額)))
FROM T_明細
GROUP BY 支店;

-- ■ Q_集計（見るときはこちら。CSV が 2 つに分かれた年度は T_集計 に 2 行ずつ入るので、ここで足す）
SELECT 年度, 支店, Sum(件数) AS 件数計, Sum(金額合計) AS 金額計
FROM T_集計
GROUP BY 年度, 支店;
