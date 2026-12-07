package main

// The BoQ lists (Sales BoQ List .xlsm) are read whole: the window looks for the names it needs at the top of the
// sheet and in the header row, so the program sends the sheet as it is, row by row, instead of the Data columns.

import (
	"bytes"
	"fmt"
	"io"
	"os"
	"regexp"
	"strings"
)

// sheetGrid is a sheet as the window gets it: rows from row 1, each cell a text, a number or nil, each row up to its
// last cell with something in it (an empty row is []).
type sheetGrid struct {
	Sheet    string  `json:"sheet"`
	Date1904 bool    `json:"date1904"`
	Rows     [][]any `json:"rows"`
	// Why that sheet, when the program picked it (want ""): "protegida", "agrupada", "BoQ" or "".
	Reason string `json:"reason,omitempty"`
	// The first rows of the other sheets, where the window looks for the Order Date when the sheet read has none.
	Tops []gridTop `json:"tops,omitempty"`
	// The sheet was filtered in Excel: its hidden rows are read like the others, and the window says so (unfilter.go).
	Note string `json:"note,omitempty"`
	// The sheets of the file, for the window to offer another one; Missing, the sheet chosen for the file that it no
	// longer has (sheetpick.go).
	Sheets  []string `json:"sheets"`
	Missing string   `json:"missing,omitempty"`
}

type gridTop struct {
	Sheet string  `json:"sheet"`
	Rows  [][]any `json:"rows"`
}

// topRows is how much of the other sheets goes in Tops: the order data is in the first rows.
const topRows = 12

var (
	protectionTag = regexp.MustCompile(`<([A-Za-z0-9]+:)?sheetProtection[\s/>]`)
	groupedName   = regexp.MustCompile(`(?i)^boq[\s_-]*grouped`)
	// The date and time in the name of a grouped sheet: BoQ_Grouped_02072026 145339 (ddmmyyyy hhmmss).
	nameStamp = regexp.MustCompile(`(\d{2})(\d{2})(\d{4})[ _-]?(\d{2})(\d{2})(\d{2})`)
)

// boqSheet picks the sheet of a Sales BoQ List to read, among those with "SAP POS Number" in the first rows: a
// protected one (the padlock on the tab) if there is one; else BoQ_Grouped (the newest, by the date in its name); else
// the one called BoQ; else the first. -1 when no sheet has the column.
func boqSheet(pk *xlsxPackage, sheets []sheetRef, sst []string) (int, string) {
	isList := make([]bool, len(sheets))
	for i, s := range sheets {
		f := pk.file(s.part)
		if f == nil {
			continue
		}
		eachRow(f, sst, 40, func(_ int, row []rowCell) bool {
			for _, c := range row {
				if normHeader(c.text()) == "sap pos number" {
					isList[i] = true
					return false
				}
			}
			return true
		})
	}
	for i, s := range sheets {
		if isList[i] && protectedSheet(pk, s) {
			return i, "protegida"
		}
	}
	best, bestStamp := -1, ""
	for i, s := range sheets {
		if !isList[i] || !groupedName.MatchString(s.name) {
			continue
		}
		stamp := ""
		if m := nameStamp.FindStringSubmatch(s.name); m != nil {
			stamp = m[3] + m[2] + m[1] + m[4] + m[5] + m[6]
		}
		if best < 0 || stamp > bestStamp {
			best, bestStamp = i, stamp
		}
	}
	if best >= 0 {
		return best, "agrupada"
	}
	for i, s := range sheets {
		if isList[i] && normHeader(s.name) == "boq" {
			return i, "BoQ"
		}
	}
	for i := range sheets {
		if isList[i] {
			return i, ""
		}
	}
	return -1, ""
}

// protectedSheet says whether a sheet is protected (Revisão > Proteger Planilha): its XML has a sheetProtection.
func protectedSheet(pk *xlsxPackage, s sheetRef) bool {
	f := pk.file(s.part)
	if f == nil {
		return false
	}
	rc, err := f.Open()
	if err != nil {
		return false
	}
	defer rc.Close()
	data, err := io.ReadAll(rc)
	return err == nil && protectionTag.Match(data)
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

// readGrid reads the sheet named want (in any case) of the file at p; with want "", the sheet of the BoQ list
// (boqSheet), with the first rows of the others.
func readGrid(p, want string, spec ...sheetSpec) (*sheetGrid, error) {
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
	pick, reason, missing := -1, "", ""
	if want == "" && len(spec) > 0 {
		pick, reason, missing = spec[0].choose(pk, sheets, sst) // the sheet chosen for the file, or a rule's
	}
	if want == "" && pick < 0 {
		if pick, reason = boqSheet(pk, sheets, sst); pick < 0 {
			return nil, fileProblem(fmt.Sprintf(`Nenhuma aba tem a coluna "SAP POS Number": não parece uma lista BoQ. Abas do arquivo: %s.`, strings.Join(names, ", ")))
		}
	}
	for i, s := range sheets {
		if want != "" && (s.name == want || pick < 0 && normHeader(s.name) == normHeader(want)) {
			pick = i
		}
	}
	if pick < 0 {
		return nil, fileProblem(fmt.Sprintf(`Não tem a aba "%s". Abas do arquivo: %s.`, want, strings.Join(names, ", ")))
	}
	g := &sheetGrid{Sheet: sheets[pick].name, Date1904: date1904, Rows: [][]any{}, Reason: reason, Sheets: names, Missing: missing}
	if want == "" {
		for i, s := range sheets {
			if i == pick || pk.file(s.part) == nil {
				continue
			}
			top := gridTop{Sheet: s.name, Rows: [][]any{}}
			eachRow(pk.file(s.part), sst, topRows, func(_ int, row []rowCell) bool {
				out := []any{}
				for _, c := range row {
					for len(out) < c.col {
						out = append(out, nil)
					}
					if len(out) == c.col {
						out = append(out, c.json())
					}
				}
				top.Rows = append(top.Rows, out)
				return true
			})
			g.Tops = append(g.Tops, top)
		}
	}
	f := pk.file(sheets[pick].part)
	if f == nil {
		return g, nil
	}
	if on, hidden := filteredSheet(f); on {
		g.Note = filterNote(g.Sheet, hidden)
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
