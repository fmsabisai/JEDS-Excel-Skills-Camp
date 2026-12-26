# JEDS Excel Skills Camp

Hands-on Microsoft Excel lessons for engineering students at the Eng. José Eduardo dos Santos (JEDS) Campus of the University of Namibia.

- **12 lessons**, from the first formula to regression, Solver, matrices and numerical methods
- **27 live labs** in the browser that test each formula again with other inputs
- **12 practice workbooks** with a check beside every task, plus solutions
- **A capstone project** with briefs for civil, electrical, mechanical and mining students

## Use it

Open `index.html` in a browser. It works without an internet connection and without installing anything. The Excel files are in `workbooks/`.

## Lessons

| | Lesson | Level |
|---|---|---|
| 1 | Set up a calculation someone else can check | Basics |
| 2 | Write one formula, fill a whole table | Basics |
| 3 | Use the functions engineers need | Basics |
| 4 | Make decisions and look up design data | Basics |
| 5 | Draw charts that hold up in a report | Core engineering |
| 6 | Clean and summarise site and lab data | Core engineering |
| 7 | Find the signal in test results | Core engineering |
| 8 | Decide which project pays | Core engineering |
| 9 | Solve equations you cannot rearrange | Advanced |
| 10 | Solve many equations at once | Advanced |
| 11 | Integrate, find roots and march through time | Advanced |
| 12 | Build tools others can trust | Advanced |

## Edit it

| To change | Edit |
|---|---|
| Lessons, labs and quizzes | `content/lessons-1.js`, `content/lessons-2.js` |
| Function finder | `content/reference.js` |
| Workbook problems | `tools/build_workbooks.py`, then run it |
| Look and colours | `assets/app.css` |

After editing a lab, run `node tests/labs.test.js`. It marks every model answer and makes sure that typed-in numbers are rejected.

## Branding

Colours, typefaces and logo placement follow the UNAM Brand Style Guide (2023). The logo belongs to the University of Namibia. The guide gives the CEIRD design section control over logo use, so get its approval before launching the site.

`data.txt` is sample data from the first version of this project.
