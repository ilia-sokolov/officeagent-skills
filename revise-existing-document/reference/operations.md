# More operations

`doc.add(operation)` queues any operation the engine supports. A `target` with `find` locates
text the same way `doc.replace` does, and takes `"match": <index>` or `"match": "all"`.

## Mark only the words that change

A tracked replacement normally marks the whole old text as deleted and the whole new text as
inserted. With `"granularity": "Minimal"` only the words that differ are marked, so the reviewer
sees ~~twelve~~ twenty-four rather than a retyped sentence:

```python
doc.add({"op": "changeText",
         "target": {"find": "continues for twelve months unless"},
         "with": "continues for twenty-four months unless",
         "granularity": "Minimal"})
```

If the words carry different formatting, the whole text is marked instead and the preview's
`warning` says so.

## Reply to or resolve a comment

Comment paths (`comment#1`, ...) come from `doc.nodes`, where `summary` shows the author and text.

```python
doc.add({"op": "comment", "target": {"kind": "comment", "path": "comment#1"},
         "action": "Reply", "text": "Confirmed with legal."})
doc.add({"op": "comment", "target": {"kind": "comment", "path": "comment#1"},
         "action": "Resolve"})
```

## Accept or reject tracked changes (only when asked)

Revision paths (`ins#2`, `del#1`, ...) come from `doc.nodes`.

```python
doc.add({"op": "revision", "target": {"kind": "revision", "path": "ins#2"}, "action": "Accept"})
doc.add({"op": "revision", "target": {"kind": "revision", "path": "author:Jane Doe"}, "action": "Reject"})
doc.add({"op": "revision", "target": {"kind": "revision", "path": "all"}, "action": "Accept"})
```

## Add a paragraph in a given style

```python
doc.insert_paragraph_after("text of the paragraph before", "New paragraph text", style="Heading2")
```

`style` is a style id as `doc.paragraphs` shows it (`styleId`), for example `Heading2`.

## Refresh a report from a workbook

A Word report or a deck whose values, tables or charts are linked to a workbook can be updated
from a new copy of that workbook:

```python
doc.refresh("figures-november.xlsx")
```

It is refused as a whole if any link cannot be updated, and the error lists each one.
