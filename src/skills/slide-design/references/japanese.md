# Japanese sentences

Rules for the sentences on Japanese slides. Use them for Japanese decks only.
They apply to titles, lead sentences, labels in diagrams and notes alike.

## State the point

- A lead sentence is a sentence that ends in 「。」, never a slogan with
  the verb left out: 「最初に、この質問から始めます。」, not
  「まずはこの質問から」.
- A title is a noun phrase without 「。」 (「料金プラン」「導入の流れ」). The
  sentence is the lead's job.
- Do not pose a question with a question word (何・なぜ・どう・どこ・いつ・誰).
  No title, lead, heading or label in the form 「〜か」 or 「〜のか？」:
  write the answer. Asking a question and answering it on the next page
  reads as AI writing.
- Do not let a pointing word (これ・それ・この・こう) stand for the thing.
  Write the thing it points at.

  | Avoid | Write |
  |---|---|
  | 何が原因か | 入力漏れの原因（タイトル）、入力漏れの7割は、備考欄に書いた依頼です。（リード文） |
  | これが原因 | 原因は備考欄への手書きです。 |
  | 解決策は、これだけ | 入力欄を1つにまとめれば、入力漏れはなくなります。 |
  | なぜ、いまこれを学ぶのか？ | 2027年4月から、月次報告はすべてこの表で出します。 |
  | どこに入力すると、うまくいくか | 依頼は「依頼内容」欄に入力します。 |
  | どう設計するか。 | 設計の進め方（タイトル）、画面は3つに分けて設計します。（リード文） |

  A question is written only on a question page, where the audience answers
  about themselves, and on a Q&A page (pages.md, Question page; patterns.md,
  Q&A). Even there, not a riddle that a later page solves
  (「このだしは、誰が作っていますか？」), but a question the audience can
  answer from their own experience (「今年の冬、コンビニのおでんを食べました
  か？」).
- Do not line up three abstract nouns (「効率化・最適化・高度化」). Write the
  concrete scene and the number: 「月末の請求処理に3日かかっています。」,
  not 「業務効率に課題があります。」

## Choose the words

Some words turn up so often in AI writing that they alone make a document
look machine-written. Use the words the readers use every day.

| Avoid | Write |
|---|---|
| 打ち手 | 対策、やること、進め方（「次の打ち手」は「次にやること」） |
| 決め手 | 理由、選ばれた理由、決めた理由（「導入の決め手」は「導入を決めた理由」） |
| 正体 | 原因、中身、内訳（「コスト増の正体」は「コスト増の内訳」） |
| 締め切り | 締切 (documents mostly write it without okurigana; use one spelling throughout a deck) |

Metaphors and phrasing that reads like a translation from English look the
same way. Say what happens.

| Avoid | Write |
|---|---|
| 年1万時間を売り場に戻します。 | 年1万時間を削減します。店長はその時間を売り場に使えます。 |

What a feature or a service does is written with the Sino-Japanese (漢語)
verbs of business writing, not the softer native (和語) ones. The native
verbs sound spoken and blur what is done.

| Avoid | Write |
|---|---|
| 写真が撮れます | 写真を撮影できます |
| 担当者に知らせます | 担当者に通知します |
| データが取れます | データを取得できます |
| 誤りを直します | 誤りを修正します |
| 一覧で見られます | 一覧で確認できます |

The same goes for short labels in a diagram: a 漢語 noun, not a phrase that
ends in a verb (「環境を作る」 becomes 「環境構築」, 「1件直す」 becomes
「初回の修正」).

Cut padding such as 「〜られるようになりました」 and 「〜することが可能になり
ます」: ten characters that say no more than 「できる」 and eat a line of the
slide. Give 「2営業日で締められるようになりました。」 its subject instead:
「月末の締めは2営業日で終わります。」 To show a change, put the old number
beside the new one (「5営業日から2営業日に」).

## Join with て before a comma

When a sentence goes on after 「、」, do not break it on the bare continuative
form (連用形, 中止形): add て.

| Avoid | Write |
|---|---|
| 申請を受け付け、2営業日で精算します。 | 申請を受け付けて、2営業日で精算します。 |
| 紙に貼って提出し、1件に20分かかります。 | 紙に貼って提出して、1件に20分かかります。 |
| 領収書を撮影し、送信します。 | 領収書を撮影して、送信します。 |

## Subject and predicate agree

After writing, look at the predicate of each sentence and check that it
answers 「何が」 and 「誰が」. If it does not, add the subject or change the
predicate.

- In 「2営業日で締まります。」 it is not clear what closes. Write
  「月末の締めは2営業日で終わります。」 or 「経理は2営業日で締められます。」
- When the subject changes halfway through a sentence, make it two
  sentences.
- Leave the subject out only when it is the same as the sentence before.

## Marks

- Parallel words are joined with 「・」 (「申請・承認・精算」). 「、」 separates
  the parts of a sentence.
- Do not type 「・」 or 「-」 as a bullet at the start of a line. Make bullets
  PowerPoint's own with `ppt_set_bullet` (SKILL.md section 7).
- Numbers are not the characters ①②③ but white digits in a filled circle
  (SKILL.md, Numbered circles).
- No colon 「：」 and no dash 「—」「―」. Times (10:00) and notes in brackets
  (「（単位：時間）」) are the exceptions. No labels such as 「結論：」 or
  「課題：」: separate the parts by layout instead, with a band, two columns
  or a table's heading column.
- Asides in （ ）, ranges with 「〜」, notes with 「※」.
- A question to the audience ends in 「？」 (「シフト作成に、毎週何時間かけて
  いますか？」). Dropping the 「？」 for 「。」 or a bare noun (体言止め) reads
  as AI writing.
- Do not join two words with a vertical bar 「｜」 (「02 ｜ 対策」「〇〇 御中 ｜
  2026年12月」); it reads as AI writing. Put each in its own text box with
  space between, or on its own line.

## Numbers

- Digits are half-width. Give the unit and the period (「2025年度は4.2億円」).
- Notes on the unit or a condition (「（単位：時間）」「税抜」) are smaller than
  the body: 12 to 14 pt in `dark2`.

## Length and line breaks

- A lead at 20 pt holds about 44 characters a line, two lines at most.
- To break it in two, put `\u000b` at a phrase (文節) boundary. The last line
  is never 1 to 3 characters (`ppt_check_typography`).
- Never start a line with a particle (に、を、が、の、まで…). In
  「スタッフ／に1人ずつ」 keep 「スタッフに1人ずつ」 together and break before
  it. `ppt_check_typography` reports it as `split_phrase`.
- Never break inside a word either (「そろ／いません」「聞き直して／います」).
  The tools cannot find this: read each line in the preview. A change of
  wording moves the breaks, so read it again after one.
- A label inside a shape is 2 to 10 characters. The explanation goes outside
  the shape.
