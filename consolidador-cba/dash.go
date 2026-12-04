package main

// Conferir sem gravar: the window draws the Power BI dashboard (KPI GHG 2026, which reads the table List1 of the
// consolidated spreadsheet) twice, from the spreadsheet as it is and as it would be after Gravar. The program sends
// both as tables with every column of the data sheet (the charts can show any of them).

import (
	"errors"
	"io/fs"
	"os"
	"strings"
)

// dashColumns are the columns of List1 the dashboard's charts use: a column of the sheet with one of these names (or
// another name for it, as canon sees it) goes with this name. Every other column goes with the name it has.
var dashColumns = []string{"Sales Doc.", "Item", "Arquivo Origem", "Created On", "SOrg.", "Material", "Order Quantity", "CC_VBAP_MATNR",
	"CC_VBAP_KWMENG", "AT_MCP2_BTF_LEN_M", "AT_MCP2_PIT_M", "AT_MCP2_CTR_CRD_TYP", "AT_MCP2_MOT_POW_M", "AT_MCP2_FKT_ANG",
	"AT_MCP2_GEA_01_RAT", "AT_MCP2_RD_POW_M", "AT_MCP2_RD_VOT", "AT_MCP2_RD_INT_TYP", "AT_MCP2_SEN_SPLR_01",
	"AT_MCP2_BLT_TYP", "AT_MCP2_MOD_LEN_M", "Length"}

// dashTable is the data sheet as the dashboard reads it: every row under the header with something in it (Power BI
// counts an item that is on two rows twice), each value a text, a number or nil, in the order of Cols.
type dashTable struct {
	Sheet string   `json:"sheet"`
	Cols  []string `json:"cols"`
	Rows  [][]any  `json:"rows"`
}

// dashOf reads the data sheet of a workbook (the one readPlanilha finds) for the dashboard. No workbook (nil) or no
// data sheet gives an empty table.
func dashOf(data []byte) (dashTable, error) {
	t := dashTable{Cols: []string{}, Rows: [][]any{}}
	if len(data) == 0 {
		return t, nil
	}
	pk, err := packageOf(data)
	if err != nil {
		return t, err
	}
	sheets, _, sst, err := pk.book()
	if err != nil {
		return t, err
	}
	for i, s := range sheets {
		if strings.EqualFold(s.name, dataSheet) {
			sheets[0], sheets[i] = sheets[i], sheets[0]
			break
		}
	}
	for _, s := range sheets {
		part := pk.file(s.part)
		if part == nil {
			continue
		}
		headerRow := 0
		var at []int // column of the sheet -> position in Cols, -1 for the others
		err := eachRow(part, sst, headerScan, func(n int, row []rowCell) bool {
			cols := trimmed(rowTexts(row))
			if !hasKeyColumns(cols) {
				return true
			}
			headerRow = n
			known := map[string]string{}
			for _, c := range dashColumns {
				known[canon(c)] = c
			}
			at = make([]int, len(cols))
			taken := map[string]bool{}
			for j, h := range cols {
				at[j] = -1
				k := canon(h)
				if h == "" || taken[k] {
					continue // the first column with the name, as Gravar sees it
				}
				name := h
				if n, ok := known[k]; ok {
					name = n
				}
				taken[k] = true
				at[j] = len(t.Cols)
				t.Cols = append(t.Cols, name)
			}
			return false
		})
		if err != nil {
			return t, err
		}
		if headerRow == 0 {
			continue
		}
		t.Sheet = s.name
		err = eachRow(part, sst, 0, func(n int, row []rowCell) bool {
			if n <= headerRow || !anyFilled(row) {
				return true
			}
			out := make([]any, len(t.Cols))
			for _, c := range row {
				if c.col < len(at) && at[c.col] >= 0 && !c.blank() {
					out[at[c.col]] = c.json()
				}
			}
			t.Rows = append(t.Rows, out)
			return true
		})
		return t, err
	}
	return t, nil
}

// conferenceResult is what Conferir sem gravar answers: what Gravar would do, and the dashboard's table before and after.
type conferenceResult struct {
	Result gravarResult `json:"result"`
	Before dashTable    `json:"before"`
	After  dashTable    `json:"after"`
}

func conferir(path string, req gravarReq) (conferenceResult, error) {
	var out conferenceResult
	before, err := os.ReadFile(path)
	if err != nil && !errors.Is(err, fs.ErrNotExist) {
		return out, err
	}
	res, after, err := conferirPlanilha(path, req)
	if err != nil {
		return out, err
	}
	out.Result = res
	if out.Before, err = dashOf(before); err != nil {
		return out, err
	}
	out.After, err = dashOf(after)
	return out, err
}

var errNoPlanilha = errors.New("A planilha ainda não existe: ela é criada na primeira gravação.")

// painel is the dashboard's table of the spreadsheet as it is, for the Painel.
func painel(path string) (dashTable, error) {
	data, err := os.ReadFile(path)
	if errors.Is(err, fs.ErrNotExist) {
		return dashTable{}, errNoPlanilha
	}
	if err != nil {
		return dashTable{}, err
	}
	return dashOf(data)
}
