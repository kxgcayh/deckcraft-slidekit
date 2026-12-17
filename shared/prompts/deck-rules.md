# Deck Content Rules

`deck.json` holds the content; the template supplies all design.

```json
{"title": "The water cycle", "slides": [
  {"layout": "Title and content",
   "content": {"Title": "Water moves in a loop", "Content": ["The sun warms the sea", "\tSome water turns into vapor"]},
   "notes": "What to say"}
]}
```

Use layout and placeholder names exactly as `describe` lists them. Give every placeholder a value:

| Value | Meaning |
| --- | --- |
| `"text"` | One paragraph |
| `["line", "\tnested line"]` | Paragraphs or bullets; each leading tab goes one level deeper |
| `{"picture": "photo.jpg", "alt": "What it shows"}` | A picture, with its path relative to `deck.json` |
| `{"chart": "column", "categories": ["Mon"], "series": {"Rain in mm": [2]}}` | `column`, `bar`, `line`, `pie`, `doughnut`, `area` or `stackedColumn` |
| `{"table": [["Word", "Meaning"], ["Vapor", "Water as gas"]]}` | A table; the first row is the header |
| `null` | Leave the prompt for the user, and tell them |

- Stay within the size `describe` gives. It is an estimate; the build measures the real text.
- Put one message on each slide and say it in the title.
- Choose the layout that suits the content, and avoid repeating one layout many times in a row.
- Never invent facts or figures. Use the user's numbers, or label them as example data on the slide.
- Do not type bullet characters or numbers; the template adds them.
