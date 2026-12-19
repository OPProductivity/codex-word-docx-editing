# Planning an edit in an open Word document

Use [live-word.md](live-word.md) for the commands. The helper edits an open, saved main document through its existing Word instance. For a planning-only request, stop after preview. Keep the plan and the preview separate. Never run apply as a way to discover what the plan does.

## Start with the writer's wording

1. Confirm the full local path and the approved scope. Take a helper snapshot **before** drafting the plan. For authorized edits use snapshot --for-edit and keep the printed recovery snapshot unchanged. For read-only planning use plain snapshot. Use that same snapshot throughout the review. If the writer approved a passage from an older version, compare that passage again. Do not refresh a snapshot just to make a stale plan pass.
2. Inspect the snapshot only. The default paragraph map collapses repeated spaces and trims edges. For exact text, use inspect_docx_text.py --docx <snapshot.docx> --json and inspect raw_text, flags, and neighboring paragraphs. raw_text joins XML text nodes. Breaks, tabs and review markup can change what Word actually sees. If the map and preview disagree, inspect the snapshot's XML locally or stop. Never normalize the anchor, convert curly quotes or substitute ordinary spaces for nonbreaking spaces.
3. Build one UTF-8 plan. Each old targets original text. Order in the array does not create dependencies. Prefer short whole phrases. Preserve exact punctuation, separators and citation boundaries. Use context to disambiguate a repeated phrase without rewriting surrounding text.
4. Run preview with the original snapshot. It includes the schema checks. Compare every left + before + right and left + after + right against the request, including capitalization, punctuation, doubled or missing spaces and inherited styles. Check annotations and tracking separately. Paragraph numbers count XML paragraphs from one, including tables. They are hints, not stable IDs. The preview shows the intended final text, not the tracked change display. It cannot infer user intent.
5. Resolve every warning. Correct the plan and generate a new preview file if necessary. Do not edit the receipt. Pass that exact preview and the same plan to apply. Do not request approval again for already approved unambiguous work. If the request itself is ambiguous, ask. Never omit an action or suppress a refusal. After a successful batch, snapshot again before planning the next one.

## Marking passages without deleting them

Use `[{"old":"Proposed cut.","strike":true}]` for single strikethrough and `strike: false` to remove it. Include a trailing space within old only when that space belongs to the proposed cut. Each strike setting counts as one action. Do not use delete for a proposed cut. A paragraph-start navigation bookmark does not require special plan syntax. Preview blocks protected bookmark ranges and other unsupported structures.

## Exact targeting

To edit the second occurrence of a title, supply a unique containing phrase in the same paragraph. Only old changes. Context must contain old exactly once, with exact whitespace. If the context itself occurs more than once, expand it. If two passages differ only by whitespace, include additional distinguishing words or stop. Do not guess by position.

```json
[
  {"old":"Winter Notes","context":"My second copy of Winter Notes disappeared.","italic":true,"highlight":"yellow","comment":"Check the edition."}
]
```

If a passage occurs twice within one sentence, context can be a short fragment ending at the chosen occurrence. The engine rejects overlapping original targets. It cannot select by occurrence number. Combine edits to the same target. To change only part of a word intentionally, supply a wider unique context and allowPartialWord true only when the writer's request requires that fragment. Prefer editing the complete word when possible. The flag is per edit and also covers partial spans. Inspect both sides carefully. No global bypass exists.

## Replacements and spans

To change Monday to Tuesday and italicize the new word, use one operation. A second edit for Tuesday would target an existing Tuesday. A potential chain is refused unless the separate original occurrence is explicitly located with context.

```json
[
  {"old":"Monday","new":"Tuesday","italic":true},
  {"old":"the short book","new":"my copy of Winter Notes","spans":[{"text":"Winter Notes","italic":true,"comment":"Title checked."}]}
]
```

A span annotates an exact substring of the resulting phrase. It cannot narrow a replacement. Each span text must occur once there. Combine its properties in one object. Do not mix spans and whole-phrase annotations. Do not widen a replacement across differently formatted runs. A native comment does not imply a tracked text edit. Never change Word reviewer settings.

## Spaces, tracking and limits

```json
{"track":true,"edits":[
  {"old":"spare ","context":"A spare word.","delete":true},
  {"old":"edition","insertBefore":"first "},
  {"old":"chapter","insertAfter":" four"}
]}
```

Deletion includes the intended separator. Insertion text includes any needed spaces. Inserting “first” without a trailing space before “edition” produces “firstedition”. Check both joins. Do not insert twice at the same gap. Insert and delete are standalone operations. Replacing an entire anchor to force a formatted insertion changes the tracked revision boundaries. Do not do that without authorization.

Use true for requested temporary tracking or omit track to inherit. False is invalid for track. With tracking enabled, Word can expose inserted and deleted text together. Do not treat that combined text as final prose or accept revisions automatically. A replacement with formatting might not yield a separate formatting revision. Verify the actual review output before promising one. If a distinct review record is essential, test that requirement in the trial. Reject hidden text, structures, existing or adjacent review markup and edits outside the main story. For authorized unsupported operations read [word-session.md](word-session.md) before saving or closing anything. Never use that route to bypass a live refusal.

Use one nonempty printable line per literal. Nonbreaking spaces are supported. Tabs, line breaks, soft hyphens, whitespace-only edits, regex selectors and empty replacements are unsupported. Use JSON booleans. Repeated keys at any depth are errors. Color names are case-sensitive. See live-word.md for the palette and comment limits.

One text change plus italics, a highlight and a comment consumes four actions at one anchor. Two spans with three annotations each cost six actions plus one if the text changes. Count requested actions separately from Word revisions. Keep within 16 anchors and 32 actions and leave headroom for reviews. Never prequeue batches.

## What preview can and cannot check

The receipt binds the path, saved package digest, plan bytes, exact before/after context and annotations. Preview works offline and does not reread the live file. Apply checks the binding against the fresh backup, then rehearses in Word, compares the live baseline and verifies the saved result. A receipt detects accidental changes. It is not a signature of approval. A freshly generated receipt cannot validate what the writer originally intended. Inspect all warnings and the actual prose yourself. A plan for a different file or different contents requires a fresh review.

For an isolated schema and targeting regression test run word_plan_tests.py with the skill interpreter. It creates synthetic files and never contacts Word.
