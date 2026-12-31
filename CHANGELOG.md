# Changelog

All notable changes to `@coolms/sheet-editor-angular` are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

This file starts at the version named below, which is what the registry
currently serves. Earlier alphas are deliberately not reconstructed: entries are written
in the same commit as the work they describe, and inventing the ones that
predate this file would be a worse record than not having them.

## Unreleased

- **Numbers have the signs of the person's region**: 1 234,56, 1.234,56, 1,234.56 or 1'234.56, as their profile says, in the
  cells, in the cell being edited, in the lists of a filter, in the rules for colours and in what is copied. They are typed,
  pasted, found and replaced the same way. The file keeps its numbers as before, whoever saves it, and a cell copied in
  the workbook or an option picked in a cell is taken as it stands.
- **A number typed with signs between its thousands is a number** and is shown with them. It was a text no sum counted.
- **A formula writes numbers in the signs of whoever looks, and `TEXT` reads its code in them**, as in Excel: with a decimal comma
  `TEXT(1234.5,"0,00")` is 1234,50 and `TEXT(1234.5,"0.00")` is `#VALUE!`. The file keeps the formula letter for letter. A text is read as a
  number in the same signs: `"1,5"*2` is 3, `VALUE(TEXT(A1,"0,00"))` is the number of A1, and `COUNTIF(A1:A9,">1,5")` counts.
- **A formula typed with semicolons takes a decimal comma** where the person's numbers have one: `=SUM(1,5;2)`.
- **A comma outside a function joins two ranges, and a number is none**: `=A1,5` was taken as a formula; it stays a text now.
- **Find and Replace read a date as it is shown**, not as the number behind it.
- **The grid covers its window before anything is scrolled**: a wide window showed columns up to Z and nothing beside them until
  the first scroll. It is covered, with a margin, on opening, on another sheet, when the window or the room beside a panel changes,
  and when it is zoomed out. A row or a column that is selected whole stays so as the grid grows.
- The bar at the bottom no longer says how many rows and columns are drawn (`1000 × 26`): it was the size of the grid and not of what the sheet holds.
- **A text that a formula gives is shown as it is**: `TEXT(1234.5,"0.00")` showed 1234.5 and `LEFT("00712",3)` showed 7, as the
  text was drawn as a number once more. The number format of the cell says nothing about a text, as in Excel.
- **A press exactly on the line between two cells chooses the cell**: it chose none, and what was typed next was lost.
- **The first date typed after a workbook is opened is a date, however quickly it is typed**: the person's date format was asked
  for while the first cell was typed, and a date left before the answer stayed text. It is asked for at the opening.
- **A workbook opens where the person left it**: the sheet, the cell, how far it was scrolled and the zoom, for reading as for
  editing, on a phone and in a wide window each its own. Where the application remembers places (`EDITOR_PLACES`); it is kept
  for the person and never in the file, so it is no change. Somebody who moves before the place is known stays where they are.
- **A workbook whose save was refused can be saved as a copy from the page it is drawn in** (`HostedEditor.copy`): the edits on the
  screen as a new file beside it, or in the folder the page names, with the pictures, charts and shapes of the version opened. The
  page offered Reload alone, which gives the edits up.
- **A full date typed into a cell without a format is a date**, as in Excel, and no longer text: it is stored as the workbook's
  own date, sorts and counts as one, and is shown in the date format of the person's profile. Day, month and a year of four
  digits, written in that format, or `2026-06-26`. `1/2`, `3-4`, a month's name, a day that does not exist, a text that begins
  with an apostrophe, a cell formatted as text, and whatever is pasted or replaced stay as they were typed. A column without a
  width of its own is made wide enough for the date.
- **Rows and columns held in place keep their lines** when the sheet is scrolled, and so do the names of the rows and columns. The
  lines stayed behind with the table, and what went by underneath showed through where they had been.
- **Text that runs over the empty cells beside it is seen whole in rows and columns held in place** as well, as in Excel: a title
  above a table was cut off at the end of its first cell once the rows were frozen.
- **A workbook that states no usual sizes has Excel's own**: 64 pixels for a column and the row its font needs, a workbook made here
  as well. Its columns were drawn more than twice as wide, so a number that fitted here was a row of marks in Excel.
- **A double click in a cell reached with the keys** puts the caret where the pointer is. In a text longer than its column it could
  land further on.
- **A saved workbook opens on the sheet that was in front**, in Excel as here: a save names it (`activeSheet`), and a workbook
  that names one opens on it. Looking at another sheet is no change: nothing is saved for it.
- **Every sheet has a cell with the cursor, and comes back to where it was left**: a sheet chosen by its tab had none, so the
  address, the formula and the tools stood empty until a cell was pressed. The first time it is the first cell shown.
- **Zooming by the buttons or the list keeps the first row and column seen**: the view moved towards the middle of the window, so a
  sheet at its beginning lost its first column with the first press. Ctrl with the wheel and two fingers keep the cell under them.
- **The tools stand on tabs**: Home, Insert, Data and View, one row of tools under their names. The row can be hidden, and a
  press on a tab shows it again. What the row has no room for leaves it for its "..." menu, the rare tools first; undo, bold and
  italic leave last. On a phone the names stand at the bottom and the tools are drawn sideways.
- **A sheet opens at its beginning on a phone also when its title is longer than the screen**: the browser brought the end of the
  title into view and the first columns were out of sight, in a workbook just opened and on another of its sheets.
- **The toolbar looks as the text editor's does**: flat buttons without a frame, a pressed one marked by its own colour, fields
  and colours of one height, on the same ground, and a finger's size on a phone and in the "..." menu. The look is the toolbar
  row's of `@coolms/core-angular` (`cms-tool`), one for every editor. Bold, italic, wrap and the alignments say to a screen
  reader whether they are pressed.
- **The functions stand in a panel beside the sheet**, in place of the toolbar's menu: under their categories, each with what it
  does, found by a search, as tiles, a list or icons only. A press puts one at the caret and the panel stays open, so the next one
  goes inside it. The panel is `cms-side-panel` of `@coolms/core-angular`, the one every editor uses; how it was left is kept for
  the person.
- **A workbook can be read and saved at an address its page names** (`EditorHost.address`), for a file somebody shared,
  which has no path among the person's own. No copy is offered of one, since there is no place beside it; the page can
  ask for the workbook with the changes made in it as a file.
- **A small card under a cell with a link says where it leads and opens it**, in a new tab: where the mouse rests on the cell,
  and on a phone, which could not follow a link by a press at all, by a tap. It closes when a menu opens, and the mouse brings
  none while something is typed in a field outside the sheet.
- **Links and separately formatted pieces of text count with the cells of a save**, one each, as the server counts them: a workbook
  with too many of them together says so when it opens and before a save, in the server's words. It was let through, and the save
  failed. Goes with a server that counts them too: an older one still takes what is refused here.
- **A workbook the server failed to open is no longer called unreadable**: with a fault of the server or no connection the editor
  says so, and that the file is unchanged. Only a file the server refuses is one that could not be read. In the dialog
  either is said in a line over the grid with Reload beside it; it stood at the foot of the grid alone, and on a phone nowhere.
- **The cursor over a link is a hand where a click follows it**: while Ctrl or Cmd is held, and at any time in a workbook open
  for reading, where a plain click follows a link now.
- **A save says how many conditions or sort orders of filters it left out**, above the grid.
- **The conditions of a filter stay when two or more of its headers are typed anew, or one is emptied**: a save says that
  no column of the sheet moved. The server went by the headers and left out the conditions of those columns, unsaid.
- **A click on a cell goes into an open formula also after scrolling far**: with the formula's own cell out of sight, the
  click left the formula and selected the cell. It puts the reference in now, Shift and a click or a drag make it a range,
  also from a cell clicked before the scroll, and the view stays where it is. The next key brings the formula back.
  A text scrolled away while it is typed is one step for Undo, whatever is added to it, and a formula takes its number
  format as it ends: it kept the one of its first part. A function chosen from the list brings the cell back, too.
- **Merging cells deletes no value nobody sees**: over a value in a hidden row or column it is refused, and says why.
- **The grid fills a window that grew**: the new room was blank until something was scrolled.
- **A phone says that a filter hides rows and that it is not saved**, in a line over the bottom bar. Only a wide screen did.
- **A date being typed stays as typed** when the person's date format is told late: it was put back, or its day could be
  read as the month.
- **F2 begins with what the cell stores**, also at once after the cursor came to it: its result could be stored over its
  formula. A text dragged into a cell after a press on a header is kept.
- **A double click in a cell puts the caret where the pointer was**, also in a text at the right or in the middle, on a
  sheet that is enlarged or made smaller, and on every line of a cell. It stood at the end, before or behind the place, or
  on the first line. Since a cell is drawn with the characters it has, it stood too far to the right in any longer text.
- **A refused link says why**: the reason stands over the grid as long as its cell is chosen. It was a message of the page
  around the editor, and a page without a place for those said nothing.
- **What is typed goes to the selected cell though it is scrolled away**: the cell comes into view and takes it, also after
  a column's or a row's header was pressed. The keys went nowhere. A cell that was being edited goes on where it was left.
- **In a dark page**, a black part of a text is drawn as other text without a colour is, and the box of the fill no longer
  shows white for a cell that has none.
- **The mark of a hidden row or column** stays when the sheet is scrolled.
- **A hidden row is left alone**: a delete, a cut, a paste and Replace all changed the rows a filter hides, unseen, and a
  copy took them along. They keep what they hold now, a copy and a search hold what is seen, and a paste goes past them.
  It is so for a row hidden by hand too: a file does not say which rows the filter of a table hides.
- **A cell is drawn with the characters it has**: the page's font drew an x between digits as a multiplication sign
  (`14x2.5`, `M11x1,5x90`) and `->` as an arrow. Only the drawing did: the file kept the letter. The lists that open over
  the sheet are drawn so too, and a phone is asked to put no curly quotes, long dashes or capitals into a cell by itself.
- **A cell pressed and left at once keeps its formula**: where the page draws a moment after a press, a second press before
  that, with Shift or on a header, stored what the cell showed over its formula.
- **A text pasted into a cell keeps its quotes**: `"quoted"` lost them, and a text that only began with a quote took the
  cells after it into its own. Quotes round a cell with a tab or a line break are still those of the clipboard.
  What was copied in the grid comes back cell for cell.
- **A copy names the file it was made from**: Save as a copy carries `copyOf`, the id of the file that was open, and after a
  copy the id of that copy. A server that does not know the field passes over it.
- **A save says which links it left out**: those that lead to a file, or to an address a workbook may not name, as the server
  counts them. A workbook saved here before says at its opening what the next save takes out.
- **A cell that is there for its link alone** has the look of its row or column, as in the workbook.
- **Where the version opened can no longer be read**, a save or a copy says that filters may be missing too, not only pictures,
  charts and shapes.
- **A workbook that names no font is drawn in Calibri 11**, which its boxes show and a save gives it. It was drawn smaller, in
  the page's own font.
- **What a save would leave out is refused where it is typed**: options of a dropdown longer than Excel takes, counted as it
  counts them, a quote twice; a text over 255 characters in a rule; a sheet with a `|` in its name in one.
- **The last result of a formula into another workbook** goes too when what changed stands behind a cell this editor
  cannot work out.
- **A save says how many rules it left out of the file**, conditional formats and rules for what may be typed that Excel could
  not read. They stay in the editor, to be put right.
- **Text that runs over from a plain cell into a filled one**, or out of a filled one, can be read on a dark page: it is black
  over the fill and the page's colour beside it.
- **A name like `YTD2024` or `Total2024` is a name**: a formula with the first showed 0, as if it were an empty cell, and the
  Names panel refused both. The panel refuses `R1C1`, `TRUE` and `FALSE`, which no spreadsheet takes for a name.
- **A change in a large sheet takes half the time**: the text of a formula is read once, not at every change.
- **A name may be in Cyrillic or any other letters**, as in Excel; formulas read such names already, only the Names panel
  refused them.
- **A rule whose formula is the same for every cell**, and takes other cells by the row it stands in, coloured all of them by
  the one drawn first.

- **One toolbar row**: what does not fit opens from "..." over the sheet, and nothing moves for it. Undo and Redo stand
  first. Borders and the functions open the same way, in the row and in that menu.
- **The sheets are tabs along the bottom**, as in Excel: a click goes to one, a double click renames it, the right button or
  the button beside them adds, moves, hides, shows and deletes.
- **The zoom is a list with a step on each side**, the same as in the Word editor.
- Removed: `SHEET_EDITOR_STATE`; the toolbar has no state to remember any more.

- **Several rows or columns at once**: with a range selected, a right-click on it keeps it, and Insert and Delete take as many
  rows or columns as are selected, in one step that Undo takes back. The menu says which: Delete rows 3 to 5.
- **Hidden rows are left alone when the rows around them are deleted**: the menu says how many are shown and go.
- **A new row or column looks like the one before it**, as in Excel: its colours, borders, formats and size.
- **A cell that goes off the page stores nothing it was not given**: with a filter on, Ctrl+Z after deleting a row could
  write the text of the selected cell over the value of a row the filter hides. The same with a cell that became a tick
  box again by Ctrl+Y.
- **The short date is shown in the person's date format**, as in Excel, where the format of a file only says "short
  date": the date format and clock of the profile, on the grid, while a cell is edited and for what is typed or pasted.
  Short date, and Short date and time, are in the Format menu. A date is read in the order its cell shows: a cell that
  puts the month first took `03/05/2026` for the third of May. The month's name, a time and a year of two digits are
  read too; before, a date typed so became text.
- **The font and size boxes always say what a cell is written in**, its own font or the workbook's. Choosing the
  workbook's font takes the cell's own away.
- **A workbook that states no row height gets the one its font needs**, as in Excel.
- **The keys that go further than one cell**: Ctrl with an arrow goes to the edge of the filled block, Home to the start
  of the row, Ctrl+Home to the first cell and Ctrl+End to the last one in use, Page Up and Page Down by a screen, and
  End followed by an arrow does what Ctrl with it does. With Shift each extends the selection. Held rows and columns are
  left out of a screen and of Home; pressed again, Home goes to the first column of all. Where nothing more is filled
  the edge is that of the grid as it is drawn, not row 1048576.
- **The arrows, Enter and Tab leave a merged cell and a checkbox**: they stopped at the first, and a checkbox took no
  such key at all.
- **Hidden sheets, rows and columns stay hidden, and can be hidden and shown again**: the sheets to choose from are those
  shown, with Hide sheet and Unhide sheet beside them; a right-click on a row or column header opens its menu with Hide
  and Unhide; a double line marks where something is hidden. The keys go over what is hidden, formulas still read it, and
  a merged cell is drawn in the part of it that is shown.
- **A cell's link can be followed**: Ctrl+click, or the cell's menu. A web address opens in a tab of its own; a place in
  the workbook (`#Sheet2!A1`, `#'Next year'!B2:C4`, a name) is gone to and selected, however far down it is. The hint of
  the cell says where its link leads.
- **A cell takes only a link that a save keeps**: an address by the rule every client shares (`linkMayLead`: `http`,
  `https`, `mailto`, `tel`), a place that is in the workbook, or a template's token. Any other is refused with the
  reason, and stays in the box to be put right. Needs `@coolms/ui-client` 0.1.0-alpha.32 or later.
- **Find shows a match that is far from the screen**, and a sheet chosen while another was scrolled down opens at its
  start: both left an empty pane.
- **Names that start with `_xlnm.`** are the spreadsheet's own and are refused for a range.
- **The cell the keys go to is always seen whole**: going up or left it stopped under the headers and the held rows and
  columns, and a sheet whose title is wider than the screen opened moved to the side.
- **On a phone the sheets have a row of their own** under the file's name: their buttons lay under Undo and Close.
- **A cell is drawn with its whole format, as in Excel**: single, double and accounting lines under the text, a line
  through it, raised and lowered text, indents, text turned to any angle or set one letter under the other, text shrunk
  to its column, repeated over it, spread over its width or centred across the empty cells beside it, text in several
  looks, all 17 pattern fills, lines from corner to corner and every line style. Numbers stand on the right, TRUE,
  FALSE and errors in the middle, and text at the bottom of its row, unless the cell says otherwise.
- **Text wider than its cell runs on over the empty cells beside it, as in Excel**: from its own side, up to a cell with
  something in it, a merged cell, the edge of a held part or the end of the sheet, and the lines it crosses are not
  drawn. What does not fit is cut off at the far end, not at the text's start.
- **A number, a date, TRUE or an error too wide for its column is shown as # marks**, never as digits cut off at one
  end; the cell itself still says it whole.
- **A workbook is drawn in its own fonts on any machine**: the faces it uses are fetched under the names it has for
  them (a Calibri cell gets the face made to Calibri's measure), each once, so its columns hold what they hold in
  Excel. A font nobody ships stays this machine's own.
- **A row's and a column's own format is drawn and kept**: an empty cell looks as its row or column does, what is typed
  there takes that look, and taking the format off one cell leaves the row's as it was.
- **A cell that names no font is drawn in the workbook's own.**
- **Rows and columns have exactly the size the workbook gives them**: a stated height, the height Excel fitted a row to,
  the sheet's usual row and column, and column widths as Excel draws them (a stored width of 9.14 is 64 pixels). A row
  with no height is fitted to its largest text, its broken lines and its turned text, and fitted again when a cell of it
  changes. A merged cell does not make its row taller.
- **A sheet with many tall rows or wide columns no longer scrolls into an empty grid.**
- **Digits kept as text are shown as they were typed** (`007`), and text only a program reads as a number (`0x1F`) stays
  text.
- **Nothing is taken as saved that was not**: a cell typed into while a save was on its way counted as saved though the
  save did not hold it. It stays unsaved now. Drawn in a page, which takes the file as saved after every save, the editor
  takes no typing while one is on its way.
- **A workbook too large to save says so while it is**: the read names how many bytes a save takes (`saveLimit`) and how
  many cells (`cellLimit`); the editor measures the workbook as it opens and when the edits rest, and shows one line above
  the grid until it fits. Such a workbook is not sent: Save, a copy and a save asked by the host page answer with the same
  line. A server that names no limit changes nothing.
- **Conditional totals count what Excel counts**: `COUNTIF(A:A, ">5")` took headings and any other text for more than five, `0`
  met empty cells, `"*"` met numbers, and an error in a range that is only looked at made the whole answer that error. A
  lookup passes over cells of another kind the same way. SUM, AVERAGE, COUNT and the others take only the numbers of the
  cells they are given, not TRUE or a number kept as text; AND and OR pass over text. An empty text is no zero.
- **Whole columns and rows** (`B:B`, `5:6`) are read in formulas and in defined names; names may be in any alphabet, stand
  for a number, and lead to a sheet of any name.
- **Over sixty more functions**: SUBTOTAL, PMT, PV, FV, NPER, NPV, VAR, VAR.S, VAR.P, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, SUMPRODUCT with a calculation for every row, TRUNC,
  CEILING, FLOOR, MROUND, QUOTIENT, LOG, LOG10, LN, EXP, PI, MEDIAN, LARGE, SMALL, RANK, RANK.EQ, STDEV, STDEV.S, STDEV.P,
  IFNA, IFS, SWITCH, CONCATENATE, TEXTJOIN, FIND, SEARCH, REPLACE, PROPER, REPT, EXACT, CHAR, TIME, HOUR, MINUTE, SECOND,
  WEEKNUM, ISOWEEKNUM, NETWORKDAYS, WORKDAY, DATEDIF, XLOOKUP, LOOKUP, CHOOSE, ROW, COLUMN, ROWS, COLUMNS, NA, ISNA, ISERR,
  ISLOGICAL, ISEVEN and ISODD. TODAY and NOW show the day in a workbook; in a template they wait for the document.
- **A row hidden by hand is not taken for a filtered one**: under a filter that asks for nothing, `SUBTOTAL(9, ...)` counts the
  hidden rows, as in Excel. A filter that does hide rows shows them again when it is removed. The server says which sheets' filters do (`filtered`); from one that does not, nothing changes.
- **A colouring rule looks at the value of a cell**, not at how it is shown: "greater than 1000" took `1,234.50` and every date
  for text and coloured the wrong cells. It compares as a formula does: text whatever its case, `*` and `?` in a text to look
  for, nothing for an error. A date typed into a rule is that day.
- **A colouring rule may compare with a cell or a formula**, `=$B$1` or `=B2*2`, as in Excel: said of the first cell of the range
  and moved along for the others. It goes with inserted and deleted rows and columns, and with a sheet that is renamed.
- **The conditions a workbook brings are shown**: a formula of its own, begins with, ends with, errors, days, duplicate and unique
  values, the top and bottom so many, above and below average. The list of rules names each; one by standard deviations is kept
  and named, not coloured. New ones may be "Formula", "Greater than or equal to", "Less than or equal to" and "Not between".
- **Several rules on one cell join**, as in Excel: a fill from one and bold from another. A rule that stops the later ones does.
- A rule without a value is not added, nor one whose formula cannot be read; `TRUE` and `FALSE` in a rule are yes and no.
- **A formula into another workbook** shows what it last gave only while what it reads in this workbook is unchanged. After
  that it shows itself, and says on hover that Excel works it out; the old result is not saved. The same for an array formula. A colouring
  rule that reads another workbook is refused in words, as Excel does.
- **A formula about a date is shown as a date**, as in Excel: `=A1+7` and `=MAX(A1:A9)` in a cell without a format take
  that of the cells they point at, and so do amounts and percentages. A day less a day stays a number.
- **A width or a height goes to every line selected**, dragged or typed; a drag took one line and left as many steps to undo
  as the mouse moved. A double click on an edge fits the line to what is in it.
- **A look or a size no longer counts the formulas again.** Making a cell bold in a sheet of 40,000 formulas took as long as
  changing a value.
- **An edit no longer copies the whole workbook** to be able to undo it: a step of the history holds what is different in it.
- **A look goes to the whole selection**: bold, italic, the font, colours, alignment, wrapping and the number format changed
  one cell of it. Whole rows and columns take it as their own, for the cells filled later too.
- **One copied cell fills the whole selection**, past the hidden rows, and so does a block it holds a whole number of times.
- **A total follows the filter**: `SUBTOTAL` counts without the rows taken out in a filter's list, on the filter's own sheet and
  from any other, as in Excel. What is taken out belongs to its sheet and its column: it hid rows on every other sheet with a
  filter, and stayed with the letter when a column was put in before it.
- **What is not known is never made into a number**: `IFERROR` put its fallback, and `COUNT` its count, in the place of a
  formula this editor does not understand, or of a total that stands in its own range. Those now say `#NAME?` and
  `#CYCLE!`. A long circle of cells is found at once.
- **Array formulas with a condition**: of `MIN(IF(A1:A9="x", B1:B9))` the rows left out count as nothing, not as zero. A
  range that `IF` or `CHOOSE` takes is the whole range, and a condition may name a date: `">=2026-01-31"`, `">=31.01.2026"`.
- **What `SUMIF` and `AVERAGEIF` add takes the size of what they test**, from its first cell on, as in Excel: `SUMIF(A1:A9, "x", B1)`
  said `#VALUE!`. A formula that leads to an empty cell shows 0.
- **A date typed as a formula shows as a date**: `=TODAY()`, `=DATE(2026,12,23)` and `=TODAY()+7` in a cell without a
  format of its own.
- **A range where one value is meant** is the cell in the formula's own row or column, and an array formula is worked out as
  one. A formula that reads another workbook shows the value it last had (`lastValue`).

- **Selecting a cell never changes it**: a formula was replaced by its result, and a formatted number by the text drawn for
  it, when the selection moved on before the focus did: with an arrow key, by dragging, Shift and a click, a row's or a
  column's header, or a pasted block. What was typed is now kept when a header is pressed next, and Delete on a selected
  column no longer empties the cell the cursor was in. A number or a result typed again just as the cell shows it is
  stored as typed. F2, a double click or a second tap after a drag,
  Shift and a click or a press on a header edits what the cell stores, not what it shows.
- **Typing on a selected cell replaces what is in it**, as in Excel, where it was added to the end before. F2, a double click
  and a second tap edit what is there. After a press on a header it goes into the first cell of that column or row, not
  into the cell that still has the cursor. Escape ends the editing and leaves the cell selected.
- **A formula that is only selected is never changed by a click or by Enter**: with `=A1*B2` selected, a click on another
  cell wrote that cell in the place of `B2`, and Enter on a formula that ends with a name took the function offered for it.
  A click writes into a formula, and functions are offered, only while it is being edited; one only opened keeps its
  references until something is changed in it. The same after Escape, and after another box took the focus: a click on a
  cell then goes to that cell.
- **A click swaps only a reference that a click put in**: with `=A1*B3` typed, a click on C5 to be done with it made it
  `=A1*C5`. A reference that was typed now stays, the formula is stored and the click goes to that cell, as in Excel. The
  one clicked last is still swapped by the next click, and so is one selected in the text of the formula. In a range begun
  by typing (`=SUM(A1:`) only the end that is clicked moves, and Shift and a click no longer grow a range from a cell
  clicked for another formula.
- **A click on the cell a selection ends at closes the selection**: after Shift and an arrow it stayed, and Delete then
  cleared all of it.
- **A typed formula never damages the workbook**: Excel reports a file as damaged when it cannot read one formula in it.
  Brackets left open are closed when the cell is left (`=SUM(B3` is stored as `=SUM(B3)`), as Excel does; a semicolon
  between arguments, which this editor always understood, is stored as the comma the file format asks for; and a formula
  that ends in the middle (`=A1+`), or has a decimal comma (`=1,5`, `=SUM(1,5;2)`), stays in the cell as text until it is
  put right. The function list opened over a
  half-written formula still goes on where the caret was.
- **Escape on a cell never closes the editor**: with nothing to take back it does nothing, as in Excel. Pressed twice, to
  leave a cell and once more out of habit, it asked whether to discard the changes, and closed the editor on a yes. A
  file open for reading still closes with it.
- **A save of an Excel file says what moved since the version it goes over**: per sheet `was`, the name it had there (null
  for a new sheet), and `rowsWere` and `columnsWere`, runs of [now, then, how many]. A server that keeps the pictures and
  shapes of the file can so move them along with their cells. What did not move is not said, and one that does not read
  the three saves as before.
- **A copy of an Excel file has its pictures, charts and shapes**: it is made with `POST /api/v1/document/xlsx/copy`, which
  takes them from the version that was opened. What a save or a copy does not keep is said above the grid until the next
  one. A workbook whose rows, columns or sheets the server cannot match with its file is not saved over it, and is
  offered as a copy.
- **A workbook keeps the order of its sheets and which are hidden**: the sheets stand as the workbook has them (one named
  with a number no longer comes first), a renamed sheet stays in its place and stays hidden, and the last sheet that is
  shown is never deleted.
- **Renaming or deleting a sheet reaches the formulas that read it**: in every sheet and in the defined names, a renamed
  sheet is read under its new name, and a reference to a deleted one becomes #REF!, as in Excel.
- **Inserting or deleting a row or a column moves everything that belongs to it**: its format, its fitted height, whether
  it is hidden, conditional formats, an array formula's range, a rule's limits that name cells, print areas, titles and
  page breaks, and the formulas and names in the rest of the workbook that point into the sheet. A reference to another
  sheet stays as it is, whole columns and rows (`B:C`, `5:6`) move, and a sheet called `Q1` or a name like
  `ITEMS2024` is never read as a cell.
- **Clearing cells keeps how they look**, as Excel's Delete key: only the content goes, with its link.
- **Typing over a cell replaces all of its content**: the kind of the value before, the pieces of its text and an array
  formula's range and result no longer stay behind. A cell that holds only a line under the text, a strike, a rotation or
  a pattern fill is kept when its bold or colour is cleared.
- **A sheet's name in any alphabet is read without quotes in a formula**, as Excel writes it, and a name Excel would take
  for a number or a cell is written in quotes.
- **General numbers fit their column, as in Excel**: as many decimals as fit, then scientific (1.23E+11) once the whole part does not; never more than 11 characters, however wide the column.
- **Editing a cell as in Excel**: a double click edits the cell with the caret where it was clicked; Enter on a selected cell commits and moves down, and F2, a double click or typing start the edit; the bottom bar shows Ready or Edit. On a phone a tap selects and a second tap edits, and the keyboard comes up only for the edit.
- **Numbers as Excel shows them**: a number is shown at 15 significant digits (a stored 87.299999999999997 reads 87.3), in General and before a mask, and a mask rounds half away from zero on the decimal digits (2.005 under 0.00 reads 2.01). The stored value, what is edited and what is saved stay exactly as the file holds them.
- **The note on opening a workbook lists each item a save would change on a line of its own**: in the order the server gives, with what its count counts ("print settings: 4 sheets", "hidden columns: 1 column"), so a line goes when its item is kept.

- **The note on opening a workbook says what a save does**: its first line reads "Saving here will change this file:", above what a save would remove or change.

- **A cell that holds only borders keeps them**: clearing its bold, italic, wrap or colours no longer deletes it with its ruled edges, as the server already keeps it.

- **What a save of a workbook would lose stands first** in the note above the grid, before the other things the read could not carry.

- An Excel file the server opens read only, because it holds what a save would lose, is shown with the reason and cannot be changed or saved.

- All tools opens from a chevron: three dots are the page's own menu.

- **Two fingers scale the grid alone**, not the toolbar and the bars around it, and the zoom at the bottom follows. Needs
  `@coolms/ui-client` 0.1.0-alpha.27 or later.

- **Drawn in a host page, the spreadsheet fills it**: it kept the size of its dialog, and named the file a second time under
  the host's bar.

- **What a spreadsheet loses is said once**: where the server names it in a whole sentence, the line is that sentence, with
  how many times it was met. Before, the sentence was followed by a second one.

## 2.0.0-alpha.4 -- 2026-12-14

- **The spreadsheet editor drawn in a host page** (`EDITOR_HOST` from `@coolms/ui-angular`, which it now requires at
  2.0.0-alpha.9): a page that draws the editor bar draws the spreadsheet in place of its dialog. It then draws no
  Close, full screen, Cancel or Save of its own; it tells the host once the workbook is read that it can save (or why
  it cannot), and when the edits change; it saves over the version the host names (If-Match), as the grid document or
  in place for an Office spreadsheet. Read only (the host's mode) takes no edit: the cells are read only, the toolbar
  is hidden, and no change, paste, undo or redo reaches the workbook. As a dialog it is unchanged.

### Changed

- **A refused copy says the server's words.** Save as a copy reads `refusalWords` from `@coolms/core-angular`: a
  declared problem says its `detail`, anything else "Something went wrong. Try again." The editor's own "A file with
  that name exists" is gone. The peer dependency on `@coolms/core-angular` is now `^2.0.0-alpha.7`, the first release
  with the rule.

## 2.0.0-alpha.3 -- 2026-10-22

### Fixed

- A sheet is saved only over the version it was read at. The editor
  reads the content and its version (`contentHash`) in one read, and every
  save sends that version as `If-Match`. A file saved by someone else since
  is refused (412) and one deleted since is not made again (404): the
  grid says so and offers Reload or Save as a copy, and never retries or
  merges on its own. A read that names no version is never saved over.
  Before, a save overwrote whatever was there, so of two people editing one
  file the later save silently replaced the earlier one.
- Save as a copy writes next to the original with overwrite off, so it
  never replaces a file of that name (409); the editor then edits the copy.

### Changed

- **Breaking: `engines.node` names exactly the Node lines CI runs.** It moves from
  `^22.22.3 || ^24.15.0 || >=26` to `^22.22.3 || ^24.15.0 || ^26.0.0`: Node 27
  and later are not declared until CI runs them. Within each line the floor is
  the highest one any package in the lockfile declares. CI checks both, from
  the matrix and the lockfile. The published code does not change.

- The selected column or row header and the function helper's current item
  put their label in `--cms-selected-fg`, the foreground on the solid mark;
  the resize grip's hover reads `--cms-primary` -- a handle is an
  affordance, and affordances are the primary by ruling.
- The selection reads `--cms-selected`, the host theme's token for "this one
  is selected", instead of the blue `--cms-primary`: the active cell's ring,
  the range's inset, the selected column or row header (its label in
  `--cms-accent-fg`, the foreground for a solid mark) and the function
  helper's current item. The resize grip's hover reads `--cms-accent`, as the
  kit's own handle does. A lit filter button, the formula cell's text and the
  input's focus ring keep `--cms-primary`: a filter that is filtering, a
  formula and focus are not selections.

### Added

- Declares `bugs` so a page imported from this package, and the catalogue,
  know where a correction is filed. The registry filled the gap from GitHub when
  the manifest was silent; the declared field is the one that holds on any
  registry.

## 2.0.0-alpha.2 -- 2026-09-03

**A pre-release, carrying no compatibility promise.** Published under the
`alpha` dist-tag.

The spreadsheet editor: a grid over an immutable sheet-document model, with
cell formats, merges, column and row sizing, and multi-sheet editing. The model
is public and separately useful -- reading or building a sheet does not require
opening a dialog -- and every mutator is a `with*` function returning a new
document, so undo and change detection are properties of the data rather than
bookkeeping in the component.

Also here: the formula engine and its parser, an Excel/Sheets-style formula
helper, filtering, conditional formatting, number formats, defined names,
find-and-replace and clipboard handling.

### Fixed

- **`@coolms/document-engine` was declared an optional peer and imported
  unconditionally**, which made the package unbuildable from a clean install.
  Only the cell font picker reads it, and it is now fetched on demand -- the
  path was already asynchronous and already had to survive the font manifest
  not arriving, so a peer nobody installed lands where a failed fetch already
  landed: the select stays on "Default".
- The install instructions never named that optional peer.
