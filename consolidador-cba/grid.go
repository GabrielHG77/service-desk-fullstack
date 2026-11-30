package main

// The BoQ lists (Sales BoQ List .xlsm) are read whole: the window looks for the names it needs at the top of the
// sheet and in the header row, so the program sends the sheet as it is, row by row, instead of the Data columns.

import (
	"bytes"
	"fmt"
	"os"
	"strings"
)

// sheetGrid is a sheet as the window gets it: rows from row 1, each cell a text, a number or nil, each row up to its
// last cell with something in it (an empty row is []).
type sheetGrid struct {
	Sheet    string  `json:"sheet"`
	Date1904 bool    `json:"date1904"`
	Rows     [][]any `json:"rows"`
}

// maxGridRows stops a sheet with formulas copied down a whole column: a BoQ list has some hundred rows.
const maxGridRows = 20000

// openBook reads an .xlsx or .xlsm whole, with the problems the user can do something about said as such.
func openBook(p string) (*xlsxPackage, error) {
	data, err := os.ReadFile(p)
	if err != nil {
		return nil, err
	}
	// .xlsx and .xlsm are zip ("PK"); with a password Excel saves another format (D0 CF 11 E0).
	if bytes.HasPrefix(data, []byte{0xd0, 0xcf, 0x11, 0xe0}) {
		return nil, fileProblem(msgPassword)
	}
	if !bytes.HasPrefix(data, []byte("PK")) {
		return nil, fileProblem(msgCorrupt)
	}
	pk, err := packageOf(data)
	if err != nil {
		return nil, fileProblem(msgCorrupt)
	}
	return pk, nil
}

// readGrid reads the sheet named want (in any case) of the file at p.
func readGrid(p, want string) (*sheetGrid, error) {
	pk, err := openBook(p)
	if err != nil {
		return nil, err
	}
	sheets, date1904, sst, err := pk.book()
	if err != nil {
		return nil, fileProblem(msgCorrupt)
	}
	pick := -1
	for i, s := range sheets {
		if s.name == want || pick < 0 && normHeader(s.name) == normHeader(want) {
			pick = i
		}
	}
	if pick < 0 {
		names := make([]string, len(sheets))
		for i, s := range sheets {
			names[i] = s.name
		}
		return nil, fileProblem(fmt.Sprintf(`Não tem a aba "%s". Abas do arquivo: %s.`, want, strings.Join(names, ", ")))
	}
	g := &sheetGrid{Sheet: sheets[pick].name, Date1904: date1904, Rows: [][]any{}}
	f := pk.file(sheets[pick].part)
	if f == nil {
		return g, nil
	}
	err = eachRow(f, sst, maxGridRows, func(n int, row []rowCell) bool {
		last := -1
		for _, c := range row {
			if !c.blank() {
				last = max(last, c.col)
			}
		}
		for len(g.Rows) < n-1 {
			g.Rows = append(g.Rows, []any{})
		}
		out := make([]any, last+1)
		for _, c := range row {
			if c.col <= last && !c.blank() {
				out[c.col] = c.json()
			}
		}
		g.Rows = append(g.Rows, out)
		return true
	})
	if err != nil {
		return nil, fileProblem(msgCorrupt)
	}
	// Rows with nothing at the end (formulas giving "" down the sheet) do not go.
	for len(g.Rows) > 0 && len(g.Rows[len(g.Rows)-1]) == 0 {
		g.Rows = g.Rows[:len(g.Rows)-1]
	}
	return g, nil
}
