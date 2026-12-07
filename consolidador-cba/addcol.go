package main

// Adicionar coluna: the person clicks the first cell of a column in a sheet of one of the files; the cell is the
// column's name (or the name the person gives it) and every cell below it, to the end of the sheet, is its data. It
// works for every file of the tab: the same sheet and cell in each one. Each value goes to the item of the same row:
// the row's Sales Doc. and Item (SAP) or SAP POS Number (BoQ lists), taken from that sheet when it has those columns,
// else from the sheet the app reads, at the same row number.

import (
	"strings"
)

// AddedCol is one column added that way. Col is the column (0 = A), Row the row of the first cell (1-based).
type AddedCol struct {
	Name  string `json:"name"`
	Sheet string `json:"sheet"`
	Col   int    `json:"col"`
	Row   int    `json:"row"`
	// Where else (the window decides per file): Scope "todos" (every file of the tab, the default) or "arquivo" (only
	// File); SheetMode, which sheet in the other files: "nome" (the one called Sheet), "lida" (the one the app reads
	// of each file) or "posicao" (the Index-th sheet, 0-based).
	Scope     string `json:"scope,omitempty"`
	File      string `json:"file,omitempty"`
	SheetMode string `json:"sheetMode,omitempty"`
	Index     int    `json:"index,omitempty"`
}

// previewRows is how much of a sheet the window gets to pick the cell from: the whole sheet, every column, up to this
// many rows (a Data sheet of the SAP has some tens of thousands).
const previewRows = 200000

// sheetPreview is the first rows of a sheet of the file, for the window to show, with the names of all the sheets.
// want "" is the sheet the app reads: for the BoQ lists the one boqSheet picks, for the SAP files main (the Data
// sheet of the settings), else the first.
func sheetPreview(p, kind, want, main string) (map[string]any, error) {
	pk, err := openBook(p)
	if err != nil {
		return nil, err
	}
	sheets, date1904, sst, err := pk.book()
	if err != nil {
		return nil, fileProblem(msgCorrupt)
	}
	names := make([]string, len(sheets))
	for i, s := range sheets {
		names[i] = s.name
	}
	pick := sheetNamed(sheets, want)
	if pick < 0 {
		pick = mainSheet(pk, sheets, sst, kind, main)
	}
	out := map[string]any{"sheets": names, "sheet": "", "rows": [][]any{}, "date1904": date1904}
	if pick < 0 {
		return out, nil
	}
	out["sheet"] = sheets[pick].name
	rows := [][]any{}
	if f := pk.file(sheets[pick].part); f != nil {
		err = eachRow(f, sst, previewRows, func(n int, row []rowCell) bool {
			for len(rows) < n-1 {
				rows = append(rows, []any{})
			}
			line := []any{}
			for _, c := range row {
				for len(line) < c.col {
					line = append(line, nil)
				}
				if len(line) == c.col {
					line = append(line, c.json())
				}
			}
			for len(line) > 0 && line[len(line)-1] == nil {
				line = line[:len(line)-1]
			}
			rows = append(rows, line)
			return true
		})
	}
	out["rows"] = rows
	out["truncated"] = len(rows) >= previewRows
	return out, err
}

// sheetNamed is the sheet with that name (exact, else in any case), or -1.
func sheetNamed(sheets []sheetRef, want string) int {
	if want == "" {
		return -1
	}
	for i, s := range sheets {
		if s.name == want {
			return i
		}
	}
	for i, s := range sheets {
		if normHeader(s.name) == normHeader(want) {
			return i
		}
	}
	return -1
}

// mainSheet is the sheet the app reads in a file of the tab.
func mainSheet(pk *xlsxPackage, sheets []sheetRef, sst []string, kind, main string) int {
	if i := sheetNamed(sheets, main); i >= 0 && kind == "boq" {
		return i // the sheet the app read of this list (chosen, or by a rule)
	}
	if kind == "boq" {
		if i, _ := boqSheet(pk, sheets, sst); i >= 0 {
			return i
		}
	} else if i := sheetNamed(sheets, main); i >= 0 {
		return i
	}
	if len(sheets) > 0 {
		return 0
	}
	return -1
}

// itemCols finds, in the first rows of a sheet, the header with the item's columns: Sales Doc. and Item (SAP) or
// SAP POS Number (BoQ lists). doc is -1 for the lists.
type itemCols struct {
	header    int // the header's row, 0 = not found
	doc, item int
}

func (k *itemCols) look(kind string, n int, row []rowCell) {
	if n > 40 || k.header > 0 {
		return
	}
	if kind == "boq" {
		for _, c := range row {
			if normHeader(c.text()) == "sap pos number" {
				k.header, k.doc, k.item = n, -1, c.col
				return
			}
		}
		return
	}
	doc, item := -1, -1
	for _, c := range row {
		if doc < 0 && canon(c.text()) == canon("Sales Doc.") {
			doc = c.col
		}
		if item < 0 && canon(c.text()) == canon("Item") {
			item = c.col
		}
	}
	if doc >= 0 && item >= 0 {
		k.header, k.doc, k.item = n, doc, item
	}
}

func cellAt(row []rowCell, col int) any {
	if col < 0 {
		return nil
	}
	for _, c := range row {
		if c.col == col {
			if c.blank() {
				return nil
			}
			return c.json()
		}
	}
	return nil
}

// columnValues reads an added column in a file: for each row below the first cell with a value, [Sales Doc., Item,
// value] (Sales Doc. nil in the BoQ lists). found is false when the file has no sheet with that name.
func columnValues(p, kind, main string, def AddedCol) (entries [][3]any, found bool, err error) {
	entries = [][3]any{}
	pk, err := openBook(p)
	if err != nil {
		return entries, false, err
	}
	sheets, _, sst, err := pk.book()
	if err != nil {
		return entries, false, fileProblem(msgCorrupt)
	}
	pick := sheetNamed(sheets, def.Sheet)
	if def.Sheet == "" && def.Index >= 0 && def.Index < len(sheets) {
		pick = def.Index // the sheet at that position
	}
	if pick < 0 {
		return entries, false, nil
	}
	f := pk.file(sheets[pick].part)
	if f == nil {
		return entries, true, nil
	}
	type pending struct {
		n         int
		doc, item any
		value     any
	}
	var keys itemCols
	var list []pending
	err = eachRow(f, sst, 0, func(n int, row []rowCell) bool {
		keys.look(kind, n, row)
		if n <= def.Row {
			return true
		}
		v := cellAt(row, def.Col)
		if v == nil {
			return true
		}
		if s, ok := v.(string); ok && strings.TrimSpace(s) == "" {
			return true
		}
		e := pending{n: n, value: v}
		if keys.header > 0 && n > keys.header {
			e.doc, e.item = cellAt(row, keys.doc), cellAt(row, keys.item)
		}
		list = append(list, e)
		return true
	})
	if err != nil {
		return entries, true, err
	}
	if keys.header == 0 && len(list) > 0 {
		// The sheet has no item columns: the item of the same row in the sheet the app reads.
		m := mainSheet(pk, sheets, sst, kind, main)
		if m >= 0 && m != pick {
			if mf := pk.file(sheets[m].part); mf != nil {
				byRow := map[int][2]any{}
				var mk itemCols
				err = eachRow(mf, sst, 0, func(n int, row []rowCell) bool {
					mk.look(kind, n, row)
					if mk.header > 0 && n > mk.header {
						byRow[n] = [2]any{cellAt(row, mk.doc), cellAt(row, mk.item)}
					}
					return true
				})
				if err != nil {
					return entries, true, err
				}
				for i := range list {
					k := byRow[list[i].n]
					list[i].doc, list[i].item = k[0], k[1]
				}
			}
		}
	}
	for _, e := range list {
		if e.item == nil {
			continue
		}
		entries = append(entries, [3]any{e.doc, e.item, e.value})
	}
	return entries, true, nil
}
