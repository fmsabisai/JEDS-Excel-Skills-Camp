# JEDS Excel Skills Camp

Hands-on Microsoft Excel lessons for engineering students at the Eng. José Eduardo dos Santos (JEDS) Campus of the University of Namibia.

- **8 first steps** for people who have never used a computer or Excel, with mouse and keyboard practice, a tour of the Excel window and a practice window that guides each click
- **12 engineering lessons**, from the first formula to regression, Solver, matrices and numerical methods
- **4 PDF guides** to print: beginner guide, map of the Excel window, formula and shortcut sheet, engineering lesson book
- **4 free textbooks** as PDF
- **28 live labs** in the browser that test each formula again with other inputs
- **13 practice workbooks** with a check beside every task, plus solutions
- **A capstone project** with briefs for civil, electrical, mechanical and mining students

## Use it

Open `index.html` in a browser. It works without an internet connection and without installing anything. The Excel files are in `workbooks/`, our guides in `pdf/` and the textbooks in `books/`.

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
| First steps, book list | `content/start.js` |
| Practice window, mouse and keyboard practice | `assets/beginner.js` |
| PDF guides | `tools/build_pdfs.js`, then run it. It uses the same content as the website, so run it after every change to a lesson |
| Lessons, labs and quizzes | `content/lessons-1.js`, `content/lessons-2.js` |
| Function finder | `content/reference.js` |
| Workbook problems | `tools/build_workbooks.py`, then run it |
| Look and colours | `assets/app.css` |

After editing a lab, run `node tests/labs.test.js`. It marks every model answer and makes sure that typed-in numbers are rejected.

## Textbooks and licences

The files in `books/` are unchanged copies.

| File | Authors | Licence | Source |
|---|---|---|---|
| `beginning-excel-2019.pdf` | Brown, Lave, Puncochar, Romey, Schatz, Schneider, Shingledecker (Open Oregon) | CC BY 4.0, with sections under CC BY-NC-SA 3.0 | [openoregon.pressbooks.pub](https://openoregon.pressbooks.pub/beginningexcel19/) |
| `excel-for-contractors.pdf` | Lave, Bredleau, Puncochar, Romey, Schatz, Schneider, Davis (Open Oregon) | CC BY 4.0, with sections under CC BY-NC-SA 3.0 | [openoregon.pressbooks.pub](https://openoregon.pressbooks.pub/constructionexcel/) |
| `introductory-statistics-2e.pdf` | Illowsky, Dean (OpenStax) | CC BY-NC-SA 4.0 | Access for free at [openstax.org](https://openstax.org/details/books/introductory-statistics-2e) |
| `computers-for-beginners.pdf` | Virginia Beach Public Library, after Denver Public Library | CC BY | see `content/start.js` |

The first steps and the beginner guide adapt parts of these books, so they are shared under [CC BY-NC-SA 4.0](https://creativecommons.org/licenses/by-nc-sa/4.0/). This does not cover the UNAM logo. Do not sell this material.

## Branding

Colours, typefaces and logo placement follow the UNAM Brand Style Guide (2023). The logo belongs to the University of Namibia. The guide gives the CEIRD design section control over logo use, so get its approval before launching the site.

`data.txt` is sample data from the first version of this project.
