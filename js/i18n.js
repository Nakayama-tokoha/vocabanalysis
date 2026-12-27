// 画面の日本語→英語。文言を変えたらここも更新する
let LANG='ja';
const EN=Object.fromEntries(`複数ファイルはまとめて選択してください。|Select all files at once.
ファイル|File
全体|All files
カバーtoken数|Covered tokens
カバー単位数|Covered units
カヴァレッジ|Coverage
ファイル別と全体|By file and overall
ファイル別のバンドtoken率|Token % by band for each file
バンド別(全体)|By band (all files)
ファイル別の結果|Results by file
supplementary list(カバー語として扱う語。改行かカンマ区切り)|Supplementary list (counted as covered; comma or newline)
判定の確認|Grouping check
見出し語に変換された語だけ表示|Show only words converted to a headword
語形(頻度, 根拠)|Forms (freq., rule)
表層形|Surface form
手動指定|Manual group
助動詞・縮約形の規則|Auxiliary / contraction rule
代名詞・指示詞の規則|Pronoun / demonstrative rule
保護語(語尾を削らない)|Protected word (no suffix stripping)
flemmaリスト|flemma list
不規則変化表|Irregular forms table
語尾規則|Suffix rule
語尾規則 + 接辞規則|Suffix rule + affix rule
flemmaリスト + 接辞規則|flemma list + affix rule
不規則変化表 + 接辞規則|Irregular forms table + affix rule
リストの見出し語|List headword
e_lemmaリスト|e_lemma list
複数形規則|Plural rule
区分の列(任意)|Group-by column (optional)
共起語|Collocates
共起語分析|Collocation analysis
ノード語(改行かカンマ区切り)|Node words (comma or newline)
コーパス1の全語をノード語にする|Use all Corpus 1 words as node words
範囲|Window
左|Left
右|Right
最小共起頻度|Min. co-frequency
並べ替え|Sort by
頻度|Frequency
t値|t-score
分析タブで「分析する」を実行したあとに使います。単位・除外語・数字・固有名詞の設定は分析と同じです。lemmaは品詞を区別しません。論文の設定は、範囲5・1000万語あたり30以上・logDice 5以上・方向性にチェックです。|Run Analyze first. Unit, exclusions, numbers and proper nouns follow the analysis settings. Lemma ignores POS here. Settings in the paper: window 5, 30+ per 10 million, logDice ≥ 5, directionality on.
共起語を分析|Analyze collocates
共起語のカヴァレッジ|Collocate coverage
共起token数|Co-occurring tokens
共起語の種類|Collocate types
共起語の一覧|Collocate list
共起頻度|Co-frequency
全体の頻度|Corpus frequency
CSVで出力|Export CSV
並べ替え|Sort by
共起頻度|Co-frequency
または1000万語あたり|or per 10 million words:
以上|or more
方向性: ノード語が共起語を引き寄せる組だけ(ΔP)|Directionality: keep pairs where the node attracts the collocate (ΔP)
ΔP(共起語|ノード語)|ΔP(collocate|node)
DP(分布の偏り、小さいほど均等)|DP (dispersion; lower = more even)
ノード語|Node word
共起語|Collocate
ノード語の頻度|Node frequency
共起語の頻度|Collocate frequency
ΔP(ノード語|共起語)|ΔP(node|collocate)
方向|Direction
出現ファイル数|Files with pair
出現行数|Rows with pair
共起語の範囲|Collocation window
語 右|words, right
語|words
以下の2つの分析に共通です。分析タブで「分析する」を実行したあとに使います。単位・除外語・数字・固有名詞の設定は分析と同じです。|Shared by the two analyses below. Run Analyze first. Unit, exclusions, numbers and proper nouns follow the analysis settings.
共起語リストによるカヴァレッジ|Coverage by a collocation list
ペアの順序を問わない(A-B と B-A を同じとみなす)|Ignore pair order (treat A-B and B-A as the same)
リストは「ノード語」と「共起語」の2列で指定します。3語以上の表現は「追加の語の列」で指定するか、1つのセルに空白で区切って書きます(TXTは1行に語を並べる。1語目がノード語)。ノード語の前後の範囲に、リストの共起語が現れると、その語をカバーされたと数えます。|Give the list as node and collocate columns. For expressions of 3+ words use the extra word columns or put spaces inside a cell (TXT: words in one line; the first is the node). When the listed collocates appear within the window around the node, those words count as covered.
リストで分析|Analyze with list
共起語を探す分析(logDice・ΔP)|Finding collocates (logDice, ΔP)
ノード語の列|Node column
共起語の列|Collocate column
区分の列(任意。レベルなど)|Category column (optional, e.g. level)
ファイル別|By file
カバーされた語数|Covered words
カバー率|Coverage
区分別|By category
区分|Category
ノード語別|By node word
組の一覧|Pair list
文書に現れた組(CSV)|Pairs found (CSV)
現れなかった組(CSV)|Pairs not found (CSV)
すべて(CSV)|All (CSV)
出現回数|Occurrences
照合方法:|Matching:
連続した並びで照合する区分(区分の列の値。カンマ区切り。空欄なら上の設定に従う):|Categories to match as a consecutive sequence (values of the category column, comma-separated; blank = follow the setting above):
範囲内にすべてある(順不同)|All within the window (any order)
連続した並び(語順どおり)|Consecutive sequence (in order)
追加の語の列(3語以上の表現)|Extra word columns (3+ word expressions)
語の置き換え(1行に1つ。例: gonna = going to、mum = mom。右側の語数で数えます)|Word replacements (one per line, e.g. gonna = going to, mum = mom; counted by the number of words on the right)
共起語検索|Collocation search
コーパス1だけでも使えます(分析タブで「分析する」を実行する必要はありません)。縮約形・数字・除外語・語の置き換え・グループの手動指定は、設定タブの内容を使います。|Works with Corpus 1 alone (no need to run Analyze first). Contractions, numbers, exclusions, replacements and manual groups follow the Settings tab.
検索対象のコーパス:|Corpus to search:
このタブで選ぶファイル|File chosen in this tab
数え方|Counting unit
token / type(表層形)|token / type (surface form)
範囲 左|Window left
語(同じセルの中だけ)|words (within the same cell only)
ノード語(改行かカンマ区切り。空欄なら、すべての語をノード語にします)|Node words (comma or newline; blank = all words)
ノード語の最小頻度|Min. node frequency
(ノード語を指定しないときは、大きくしてください)|(raise this when no node words are given)
ノード語の品詞(選ばなければ指定なし):|Node POS (none selected = any):
共起語の品詞(選ばなければ指定なし):|Collocate POS (none selected = any):
動詞|Verb
名詞|Noun
形容詞|Adjective
副詞|Adverb
代名詞|Pronoun
限定詞|Determiner
前置詞|Preposition
接続詞|Conjunction
その他|Other
分布の単位:|Dispersion parts:
区分の列の値ごと|By category column value
行(セル)ごと|By row (cell)
等分|Equal parts
等分の数|Number of parts
(分布の指標は、この単位ごとの出現で計算します。200を超えると、続く区切りをまとめます)|(dispersion measures use occurrences per part; above 200 parts, neighbours are merged)
抽出条件(すべてを満たす組だけ表示):|Filters (only pairs meeting all are shown):
(条件なし)|(no condition)
方向性: ノード語が共起語を引き寄せる組だけ(ΔP(共起語|ノード語) ≥ ΔP(ノード語|共起語))|Directionality: only pairs where the node attracts the collocate (ΔP(collocate|node) ≥ ΔP(node|collocate))
品詞の指定は、約400万文字までのコーパスで使えます。|POS filters work for corpora up to about 4 million characters.
共起語を検索|Search collocates
共起語検索の結果|Collocation search results
本文の列|Text column
共起頻度|Co-frequency
オッズ比|Odds ratio
出現した区切り|Parts with the pair
ノード品詞|Node POS
共起語品詞|Collocate POS
語彙カヴァレッジ分析|Vocabulary Coverage Analyzer
設定|Settings
分析結果|Results
コーパス1:ワードリスト|Corpus 1: word list
コーパス2:分析対象の文書|Corpus 2: target text
コーパス2の頻度表|Corpus 2 frequency list
バンドの幅|Band size
語(0で分けない)|words (0 = no bands)
名称|Label
範囲と名称を個別に指定する|Custom ranges and labels
順位はリストの並び順(重複を除く前の行番号)です。|Rank is the row order in the list (before removing duplicates).
数え方|Counting
縮約形|Contractions
1語(don’t)|1 word (don’t)
2語(do + not)|2 words (do + not)
単位|Unit
数字を含める|Include numbers
固有名詞を含める(自動判定)|Include proper nouns (auto-detected)
除外する語(改行かカンマ区切り)|Words to exclude (comma or newline)
1語として扱う複数語(1行に1つ)|Multiword units (one per line)
グループの手動指定(lemma・flemma・word familyに適用)|Manual groups (lemma, flemma, word family)
分析する|Analyze
シート|Sheet
1行目は見出し|First row is a header
語の列|Word column
品詞の列(任意)|POS column (optional)
指定しない|None
すべての列|All columns
集計したい列(列の値ごとのカバー率)|Columns to break down (coverage per value)
読み込みました|Loaded
語をクリックするとKWICを表示します。|Click a word to see its KWIC lines.
語|Word
頻度|Freq.
バンド|Band
なし|None
バンド別|By band
token数|Tokens
token率|Token %
累計|Cumulative
単位数|Units
単位率|Unit %
リスト使用率|List used
未カバー|Not covered
値|Value
除外した固有名詞|Excluded proper nouns
語の出力(CSV)|Export words (CSV)
カバーされた語|Covered words
カバーされていない語|Uncovered words
全語|All words
まだ結果はありません。設定タブで2つのファイルを選び「分析する」を押してください。|No results yet. Choose both files in Settings and press Analyze.
設定が変わりました。「分析する」をもう一度押してください。|Settings changed. Press Analyze again.`.split('\n').map(l=>l.split('|')));
function applyLang(){const w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);let n;while(n=w.nextNode()){if(n.parentNode.closest('script,#kwic'))continue;
if(n._out!==n.data)n._ja=n.data;const k=n._ja.trim();let o=n._ja;
if(LANG=='en'){if(Object.hasOwn(EN,k))o=o.replace(k,EN[k]);else o=o.replace('単位のカヴァレッジ',' coverage').replace('token基準では','by tokens:').replace('件','hits').replace('語形:','forms: ')}
n._out=o;if(n.data!==o)n.data=o}
document.getElementById('lang').textContent=LANG=='ja'?'English':'日本語';document.documentElement.lang=LANG}

