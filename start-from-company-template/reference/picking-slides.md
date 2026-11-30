# Picking the right example slides

A good company template ships example slides for the common needs. Match each point of the brief
to one of them before writing any text.

| The point is… | Use the example that… |
| --- | --- |
| The opening | is the title slide. Put the deck title and the presenter/date in its placeholders. |
| Two to four headline figures | shows big numbers or number cards. One figure per card, a short label under each. |
| A comparison over categories or time | holds a real chart (Edit Data opens a workbook). Set its data; keep its type and colours. With no chart example, or for another chart type, use `"addChart"` on a title-and-content layout. |
| Detailed figures someone will read | holds a table. Keep it to what fits: about 6-7 rows on a widescreen slide. Split a longer table over two slides. With no table example, use `"addTable"` on a title-and-content layout. |
| Two things side by side | has two columns or a comparison layout. |
| Several items side by side (priorities, steps, options) | has columns or cards. If it holds a different number than you need, reuse it with `"columns": n` in the plan: it is rebuilt n wide in the same style. |
| A process, hierarchy or timeline | is the template's approved diagram for it. Change its labels; do not redraw it. |
| A new section | is the section divider. |
| Asks, decisions, next steps | has a title and a bulleted body, or a layout with a body placeholder. |
| The close | is the closing or "thank you" slide, if the template has one. |

Rules of thumb:

- One message per slide, stated in the title ("North's shortfall explains the miss", not "Regions").
- Reuse an example as many times as needed; copies are independent.
- Match capacity: count the items in your content and the columns, cards or rows in the example
  (`describe_template.py` reports them). Extend or split rather than cram.
- If the template's "chart" is drawn with shapes rather than a real chart, do not redraw it: use
  `"addChart"` on a layout, which makes a real chart in the template's theme colours.
- Delete every example slide you did not use, and every example sentence you did not replace.
- Leave the template's decoration, logo, footer and fonts alone.
- If nothing fits, add a slide on the closest layout (with `"addTable"` or `"addChart"` when the
  content is figures) rather than designing one.
