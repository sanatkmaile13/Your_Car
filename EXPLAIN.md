# AutoInsight (basic front-end version) - how to explain it

## Files
| File | Technology | Job |
|---|---|---|
| index.html | HTML | Structure: navbar, hero, cars section, compare section, footer |
| style.css | CSS | Looks: colours, Flexbox navbar, Grid for cards, table, mobile layout |
| cars.js | JavaScript | Data: an array of car objects (hp, type, tank, engine, seats, price) |
| script.js | JavaScript | Behaviour: show cards, search, filter, sort, compare |

## Concepts used
- HTML: semantic tags (header, nav, section, footer), input, select, button, table
- CSS: box model, Flexbox (navbar, controls), CSS Grid (car cards), hover effect, media query (mobile)
- JavaScript: array of objects, forEach, filter, sort, template strings, DOM (getElementById, innerHTML), event listeners

## Flow
1. Page loads -> cars.js defines the data -> script.js builds one card per car.
2. User types / picks a filter -> event listener runs updateList() -> filter + sort -> cards redrawn.
3. User picks two cars and presses Compare -> compareCars() builds a table; the better value turns green.

## Likely questions
- Why is script.js loaded at the bottom? So the HTML elements exist before JS looks for them.
- Why Grid for cards? auto-fill + minmax makes columns adjust to screen width.
- Where does the data come from? From the Excel sheet; tank capacity is approximate (not in the sheet).
- What is missing (next steps)? Database, backend, login, real booking. This version is front-end only.
