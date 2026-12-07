package main

// Excluir: a cell, a row (an item) or a column of the table, taken out of the files it came from (the Data sheet of
// the SAP exports, the sheet of the BoQ list the app reads) and out of the consolidated spreadsheet. Before any file
// changes, a copy of it goes to the copias folder beside the settings, so nothing is lost for good.

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"sort"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

type excluirItem struct {
	File string `json:"file"` // the source file's path
	Doc  any    `json:"doc"`
	Item any    `json:"item"`
	Key  string `json:"key"` // the item's key in the spreadsheet (itemKey)
}

type excluirReq struct {
	Kind     string        `json:"kind"`   // "sap" or "boq"
	What     string        `json:"what"`   // "cell", "row" or "column"
	Column   string        `json:"column"` // the table's column (cell and column)
	Source   string        `json:"source"` // BoQ lists: the list's column the table's one comes from ("Pitch (P)")
	Sheet    string        `json:"sheet"`  // SAP exports: the name of the Data sheet (Ajustes)
	Items    []excluirItem `json:"items"`  // cell and row
	Files    []string      `json:"files"`  // column: the source files to change (paths)
	Planilha string        `json:"-"`      // the consolidated spreadsheet ("" = leave it)
	Backup   *bool         `json:"backup"` // the spreadsheet's own .bak, as Gravar does
	Copies   string        `json:"-"`      // where the copies of the files go
	Ops      []excluirOp   `json:"ops"`    // several deletions at once; empty = the one above
	// The sheet the app read of each file (file id, then its path; sheetpick.go): the one to change.
	FileSheets map[string]string `json:"fileSheets"`
}

type excluirResult struct {
	Files    []string `json:"files"`    // names of the source files changed
	Planilha int      `json:"planilha"` // rows or cells changed in the spreadsheet (1 for a column taken out)
	Copies   string   `json:"copies"`   // the folder with the copies made before
	// Files that were filtered: the filter was taken out (unfilter.go), one sentence each.
	Unfiltered []string `json:"unfiltered,omitempty"`
}

// Columns no deletion touches: they say which item a row is.
var keyColumns = map[string]bool{canon("Sales Doc."): true, canon("Item"): true, canon("Arquivo Origem"): true}

// fromCharsOf: an SAP export without the column has its value in these characteristics (FROM_CHARS in core.js).
var fromCharsOf = map[string][]string{
	canon("Created On"):     {"CC_VBAK_ERDAT", "CC_VBAK_AUDAT", "CC_VBAP_ERDAT", "RD_MOD_REF_VBAP_ERDAT"},
	canon("SOrg."):          {"CC_VBAK_VKORG", "RD_MOD_REF_VBAK_VKORG"},
	canon("Order Quantity"): {"CC_VBAP_KWMENG", "RD_VBAP_KWMENG", "RD_MOD_REF_VBAP_KWMENG", "RD_MOD_NREF_VBAP_KWMENG"},
}

var errKeyColumn = errors.New("Sales Doc., Item e Arquivo Origem dizem de qual item é cada linha: exclua a linha inteira")

// excluirOp is one deletion of a request: several (the cells, rows or columns selected in the table) go together,
// with one copy of each file made before the first change.
type excluirOp struct {
	What   string        `json:"what"`
	Column string        `json:"column"`
	Source string        `json:"source"`
	Items  []excluirItem `json:"items"`
	Files  []string      `json:"files"`
}

// filesOf: the source files an operation changes, and for cell and row, which items in each.
func (op excluirOp) filesOf() (map[string][]excluirItem, []string) {
	byFile := map[string][]excluirItem{}
	var order []string
	add := func(p string) {
		if _, ok := byFile[p]; !ok {
			byFile[p] = nil
			order = append(order, p)
		}
	}
	if op.What == "column" {
		for _, p := range op.Files {
			add(p)
		}
	} else {
		for _, it := range op.Items {
			add(it.File)
			byFile[it.File] = append(byFile[it.File], it)
		}
	}
	sort.Strings(order)
	return byFile, order
}

func excluir(req excluirReq) (excluirResult, error) {
	var out excluirResult
	ops := req.Ops
	if len(ops) == 0 {
		ops = []excluirOp{{What: req.What, Column: req.Column, Source: req.Source, Items: req.Items, Files: req.Files}}
	}
	for _, op := range ops {
		if op.What != "cell" && op.What != "row" && op.What != "column" {
			return out, errors.New("pedido de exclusão inválido")
		}
		if op.What != "row" && keyColumns[canon(op.Column)] {
			return out, errKeyColumn
		}
	}
	// Cells first, then rows, then columns: a column taken out would move the cells after it.
	rank := map[string]int{"cell": 0, "row": 1, "column": 2}
	sort.SliceStable(ops, func(i, j int) bool { return rank[ops[i].What] < rank[ops[j].What] })
	// Every file is checked first (Excel not holding it), so a deletion never stops halfway.
	seen := map[string]bool{}
	for _, op := range ops {
		_, order := op.filesOf()
		for _, p := range order {
			if seen[p] {
				continue
			}
			seen[p] = true
			if err := writable(p); err != nil {
				return out, fmt.Errorf("%s: %w", filepath.Base(p), err)
			}
		}
	}
	if req.Planilha != "" {
		if _, err := os.Stat(req.Planilha); err == nil {
			if err := writable(req.Planilha); err != nil {
				return out, fmt.Errorf("%s: %w", filepath.Base(req.Planilha), err)
			}
		} else {
			req.Planilha = ""
		}
	}
	copied := map[string]bool{}
	copies := func(p string) error {
		if req.Copies == "" || copied[p] {
			return nil
		}
		if err := os.MkdirAll(req.Copies, 0o755); err != nil {
			return err
		}
		copied[p] = true
		out.Copies = req.Copies
		return copyFile(p, filepath.Join(req.Copies, filepath.Base(p)))
	}
	changedFiles := map[string]bool{}
	for _, op := range ops {
		one := req
		one.What, one.Column, one.Source, one.Items, one.Files = op.What, op.Column, op.Source, op.Items, op.Files
		byFile, order := op.filesOf()
		for _, p := range order {
			if err := copies(p); err != nil {
				return out, fmt.Errorf("não foi possível guardar a cópia de %s: %w", filepath.Base(p), err)
			}
			var changed bool
			var filtered []string
			var err error
			if req.Kind == "boq" {
				changed, filtered, err = excluirBoq(p, one, byFile[p])
			} else {
				changed, filtered, err = excluirSap(p, one, byFile[p])
			}
			if err != nil {
				return out, fmt.Errorf("%s: %w", filepath.Base(p), err)
			}
			if note := unfilteredNote(p, filtered); changed && note != "" && !slices.Contains(out.Unfiltered, note) {
				out.Unfiltered = append(out.Unfiltered, note)
			}
			if changed && !changedFiles[p] {
				changedFiles[p] = true
				out.Files = append(out.Files, filepath.Base(p))
			}
		}
		if req.Planilha != "" {
			if err := copies(req.Planilha); err != nil {
				return out, fmt.Errorf("não foi possível guardar a cópia de %s: %w", filepath.Base(req.Planilha), err)
			}
			if copied[req.Planilha] && out.Planilha > 0 {
				one.Backup = nil // the .bak of the spreadsheet only before the first change
			}
			n, note, err := excluirPlanilha(one)
			if err != nil {
				return out, fmt.Errorf("%s: %w", filepath.Base(req.Planilha), err)
			}
			if n > 0 && note != "" && !slices.Contains(out.Unfiltered, note) {
				out.Unfiltered = append(out.Unfiltered, note)
			}
			out.Planilha += n
		}
	}
	return out, nil
}

func writable(p string) error {
	w, err := os.OpenFile(p, os.O_RDWR, 0)
	if err != nil {
		if sharingViolation(err) {
			return errors.New("o arquivo está aberto no Excel; feche-o e exclua de novo")
		}
		return err
	}
	return w.Close()
}

// removeRows takes out the rows (1-based) from the bottom up, so the numbers of the others stay right.
func removeRows(f *excelize.File, sheet string, rows []int) error {
	sort.Sort(sort.Reverse(sort.IntSlice(rows)))
	for _, r := range rows {
		if err := f.RemoveRow(sheet, r); err != nil {
			return err
		}
	}
	return nil
}

func clearCells(f *excelize.File, sheet string, col int, rows []int) error {
	for _, r := range rows {
		if err := f.SetCellValue(sheet, cellName(col+1, r), nil); err != nil {
			return err
		}
	}
	return nil
}

// sameItem: the row's Sales Doc. and Item are the item's (written either way: "0004711", 4711).
func sameItem(row []string, iDoc, iItem int, it excluirItem) bool {
	return keyPart(cell(row, iItem)) == keyPart(it.Item) && (iDoc < 0 || keyPart(cell(row, iDoc)) == keyPart(it.Doc))
}

// excluirSap changes the Data sheet of an SAP export: each characteristic is a row there (Internal char no.), so a
// cell is that row of the item, a column those rows of every item, and a row every row of the item. Created On,
// SOrg., Order Quantity and Material are columns of their own: their cells are emptied (or, in an export without
// them, the characteristics they come from are taken out).
func excluirSap(p string, req excluirReq, items []excluirItem) (bool, []string, error) {
	f, filtered, err := openUnfiltered(p)
	if err != nil {
		return false, nil, err
	}
	defer f.Close()
	sheet, want := "", req.Sheet
	if s := req.FileSheets[p]; s != "" {
		want = s // the sheet the app read of this file
	}
	for _, s := range f.GetSheetList() {
		if strings.EqualFold(strings.TrimSpace(s), strings.TrimSpace(want)) {
			sheet = s
		}
	}
	var rows [][]string
	head := -1
	var header []string
	look := func(s string) error {
		r, err := f.GetRows(s, excelize.Options{RawCellValue: true})
		if err != nil {
			return err
		}
		for i := 0; i < len(r) && i < 30; i++ {
			h := trimmed(r[i])
			if indexCanon(h, "Sales Doc.") >= 0 && indexCanon(h, "Item") >= 0 && indexCanon(h, "Internal char no.") >= 0 {
				sheet, rows, head, header = s, r, i, h
				return nil
			}
		}
		return nil
	}
	if sheet != "" {
		if err := look(sheet); err != nil {
			return false, filtered, err
		}
	}
	if head < 0 {
		for _, s := range f.GetSheetList() {
			if err := look(s); err != nil {
				return false, filtered, err
			}
			if head >= 0 {
				break
			}
		}
	}
	if head < 0 {
		return false, filtered, errors.New("não achei a aba com Sales Doc., Item e Internal char no.")
	}
	iDoc, iItem, iChar := indexCanon(header, "Sales Doc."), indexCanon(header, "Item"), indexCanon(header, "Internal char no.")
	col := canon(req.Column)
	own := -1 // the column is one of the sheet's own (Created On, SOrg., Material, Order Quantity)
	if req.What != "row" {
		own = indexCanon(header, req.Column)
	}
	chars := map[string]bool{col: true}
	if own < 0 {
		for _, c := range fromCharsOf[col] {
			chars[canon(c)] = true
		}
	}
	var hits []int
	for i := head + 1; i < len(rows); i++ {
		r := rows[i]
		if req.What != "column" {
			match := false
			for _, it := range items {
				if sameItem(r, iDoc, iItem, it) {
					match = true
					break
				}
			}
			if !match {
				continue
			}
		}
		if req.What == "row" || own >= 0 || chars[canon(cell(r, iChar))] {
			hits = append(hits, i+1)
		}
	}
	if len(hits) == 0 {
		return false, filtered, nil
	}
	if own >= 0 {
		if req.What == "column" {
			name, _ := excelize.ColumnNumberToName(own + 1)
			err = f.RemoveCol(sheet, name)
		} else {
			err = clearCells(f, sheet, own, hits)
		}
	} else {
		err = removeRows(f, sheet, hits)
	}
	if err != nil {
		return false, filtered, err
	}
	return true, filtered, saveSwapped(f, p)
}

// excluirBoq changes the sheet of a BoQ list that the app reads (the protected one, else BoQ_Grouped, else BoQ): a
// row is every row of the SAP POS Number, a cell those rows' cells in the list's column, and a column that column.
func excluirBoq(p string, req excluirReq, items []excluirItem) (bool, []string, error) {
	g, err := readGrid(p, "", sheetSpec{Pick: req.FileSheets[p]})
	if err != nil {
		return false, nil, err
	}
	f, filtered, err := openUnfiltered(p)
	if err != nil {
		return false, nil, err
	}
	defer f.Close()
	sheet := g.Sheet
	rows, err := f.GetRows(sheet, excelize.Options{RawCellValue: true})
	if err != nil {
		return false, filtered, err
	}
	head, iPos := -1, -1
	for i := 0; i < len(rows) && i < 40 && head < 0; i++ {
		for j, v := range rows[i] {
			if normHeader(v) == normHeader("SAP POS Number") {
				head, iPos = i, j
				break
			}
		}
	}
	if head < 0 {
		return false, filtered, errors.New(`não achei a coluna "SAP POS Number"`)
	}
	src := -1
	if req.What != "row" {
		n := normHeader(req.Source)
		for j, v := range rows[head] {
			if h := normHeader(v); h == n || strings.HasPrefix(h, n+" ") || strings.HasPrefix(h, n+"(") {
				src = j
				break
			}
		}
		if src < 0 {
			return false, filtered, nil // the list does not have the column
		}
	}
	if req.What == "column" {
		name, _ := excelize.ColumnNumberToName(src + 1)
		if err := f.RemoveCol(sheet, name); err != nil {
			return false, filtered, err
		}
		return true, filtered, saveSwapped(f, p)
	}
	var hits []int
	for i := head + 1; i < len(rows); i++ {
		for _, it := range items {
			if keyPart(cell(rows[i], iPos)) == keyPart(it.Item) && keyPart(it.Item) != "" {
				hits = append(hits, i+1)
				break
			}
		}
	}
	if len(hits) == 0 {
		return false, filtered, nil
	}
	if req.What == "row" {
		err = removeRows(f, sheet, hits)
	} else {
		err = clearCells(f, sheet, src, hits)
	}
	if err != nil {
		return false, filtered, err
	}
	return true, filtered, saveSwapped(f, p)
}

// excluirPlanilha does the same in the consolidated spreadsheet: the item's rows, its cell in the column, or the
// column.
func excluirPlanilha(req excluirReq) (int, string, error) {
	f, _, unfiltered, err := openForWriting(req.Planilha, req.Backup != nil && *req.Backup)
	if err != nil {
		return 0, "", err
	}
	defer f.Close()
	lay, err := findData(f)
	if err != nil || lay == nil {
		return 0, unfiltered, err
	}
	iDoc, iItem, iFile := indexCanon(lay.header, "Sales Doc."), indexCanon(lay.header, "Item"), indexCanon(lay.header, "Arquivo Origem")
	col := -1
	if req.What != "row" {
		if col = indexCanon(lay.header, req.Column); col < 0 {
			return 0, unfiltered, nil
		}
	}
	n := 0
	if req.What == "column" {
		name, _ := excelize.ColumnNumberToName(col + 1)
		if err := f.RemoveCol(lay.sheet, name); err != nil {
			return 0, unfiltered, err
		}
		n = 1
	} else {
		keys := map[string]bool{}
		for _, it := range req.Items {
			keys[it.Key] = true
		}
		var hits []int
		for i := lay.headerRow; i < len(lay.rows); i++ {
			r := lay.rows[i]
			if keys[itemKey(cell(r, iDoc), cell(r, iItem), cell(r, iFile))] {
				hits = append(hits, i+1)
			}
		}
		if len(hits) == 0 {
			return 0, unfiltered, nil
		}
		if req.What == "row" {
			err = removeRows(f, lay.sheet, hits)
		} else {
			err = clearCells(f, lay.sheet, col, hits)
		}
		if err != nil {
			return 0, unfiltered, err
		}
		n = len(hits)
	}
	return n, unfiltered, saveSwapped(f, req.Planilha)
}

// copiesDir is a new folder for the copies of one deletion, beside the settings.
func copiesDir(cfgPath string) string {
	return filepath.Join(filepath.Dir(cfgPath), "copias", time.Now().Format("2006-01-02 150405"))
}
