# Vocabulary Coverage Analyzer / 語彙カヴァレッジ分析
Browser-based lexical coverage tool (CSV / XLSX / TXT). Files are processed in your browser.

## 公開方法 (GitHub Pages)
1. GitHubで新しいリポジトリ(Public)を作る
2. このフォルダの中身をすべてアップロード(Add file → Upload files)
3. Settings → Pages → Deploy from a branch → main / (root) → Save

更新は、変更したファイルを同じ場所にアップロードして Commit するだけです。

## 構成
- index.html : 画面 / css/style.css : 見た目
- js/app.js : 分析 / js/tagger.js : 品詞補正 / js/i18n.js : 英語表示
- テスト: `npm install && npm test`

品詞と固有名詞の判定は自動で、誤りがあります。lemma単位ではKWICで品詞を手動修正できます(再読み込みすると消えます)。

## 辞書データ / Data credits (data/wordlists.js)
- lemma: Someya, Y. (1998). English lemma list with no hypenated words. Retrieved on December 21st, 2026, from https://www.laurenceanthony.net/software/antconc/
- flemma: 作者が用意したリストを使用しています。
