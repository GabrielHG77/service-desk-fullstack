package main

import (
	"fmt"
	"path/filepath"
	"testing"

	"github.com/xuri/excelize/v2"
)

// livro writes a workbook: each sheet as rows from row 1 (nil leaves the cell empty).
func livro(t *testing.T, name string, order []string, sheets map[string][][]any) string {
	t.Helper()
	f := excelize.NewFile()
	for i, s := range order {
		if i == 0 {
			f.SetSheetName("Sheet1", s)
		} else {
			f.NewSheet(s)
		}
		for r, row := range sheets[s] {
			for c, v := range row {
				if v == nil {
					continue
				}
				ref, _ := excelize.CoordinatesToCellName(c+1, r+1)
				f.SetCellValue(s, ref, v)
			}
		}
	}
	p := filepath.Join(t.TempDir(), name)
	if err := f.SaveAs(p); err != nil {
		t.Fatal(err)
	}
	return p
}

func TestColunaAdicionadaNasListas(t *testing.T) {
	boq := [][]any{
		{"Obra"},
		{nil, nil, nil, "Order Date:", 46240},
		{}, {},
		{"Layout Position Number", "SAP POS Number", "Qty of Modules", "Obs da obra"},
		{"CC-10", 10, 1, "conferido"},
		{"CC-20", 20, 2, nil},
		{"CC-20b", 20, 0, "repetida"},
	}
	notas := [][]any{{"Notas"}, {}, {}, {}, {"Comentário"}, {"primeira"}, {"segunda"}}
	p := livro(t, "Obra_Sales_BoQ_List_R15_REV01.xlsx", []string{"BoQ", "Notas"}, map[string][][]any{"BoQ": boq, "Notas": notas})

	pre, err := sheetPreview(p, "boq", "", "")
	if err != nil {
		t.Fatal(err)
	}
	if fmt.Sprint(pre["sheets"]) != "[BoQ Notas]" || pre["sheet"] != "BoQ" || len(pre["rows"].([][]any)) != 8 {
		t.Fatalf("prévia = %v", pre)
	}
	if pre2, _ := sheetPreview(p, "boq", "notas", ""); pre2["sheet"] != "Notas" {
		t.Errorf("a aba escolhida: %v", pre2["sheet"])
	}

	// D5 ("Obs da obra"): os valores abaixo, cada um com o SAP POS Number da linha.
	got, found, err := columnValues(p, "boq", "", AddedCol{Sheet: "BoQ", Col: 3, Row: 5})
	if err != nil || !found || fmt.Sprint(got) != "[[<nil> 10 conferido] [<nil> 20 repetida]]" {
		t.Errorf("BoQ: %v %v %v", got, found, err)
	}
	// Outra aba, sem SAP POS Number: o item da mesma linha na aba que o app lê.
	got, found, err = columnValues(p, "boq", "", AddedCol{Sheet: "Notas", Col: 0, Row: 5})
	if err != nil || !found || fmt.Sprint(got) != "[[<nil> 10 primeira] [<nil> 20 segunda]]" {
		t.Errorf("Notas: %v %v %v", got, found, err)
	}
	if _, found, _ = columnValues(p, "boq", "", AddedCol{Sheet: "Outra", Col: 0, Row: 1, Index: -1}); found {
		t.Errorf("aba que não existe")
	}
	// Pela posição: a 2ª aba de cada arquivo, seja qual for o nome dela.
	got, found, err = columnValues(p, "boq", "", AddedCol{Col: 0, Row: 5, Index: 1})
	if err != nil || !found || fmt.Sprint(got) != "[[<nil> 10 primeira] [<nil> 20 segunda]]" {
		t.Errorf("pela posição: %v %v %v", got, found, err)
	}
}

func TestColunaAdicionadaNoSap(t *testing.T) {
	data := [][]any{
		{"Sales Doc.", "Item", "Internal char no.", "Val from", nil, "Obs"},
		{4711, 10, "AT_MCP2_PIT_M", 60, nil, "urgente"},
		{4711, 10, "AT_MCP2_MOD_LEN_M", 1000, nil, nil},
		{4711, 20, "AT_MCP2_PIT_M", 72, nil, "ok"},
	}
	p := livro(t, "BR10_06.xlsx", []string{"Capa", "Data"}, map[string][][]any{"Capa": {{"Relatório"}}, "Data": data})
	if pre, _ := sheetPreview(p, "sap", "", "Data"); pre["sheet"] != "Data" {
		t.Errorf("abre na aba Data: %v", pre["sheet"])
	}
	got, found, err := columnValues(p, "sap", "Data", AddedCol{Sheet: "Data", Col: 5, Row: 1})
	if err != nil || !found || fmt.Sprint(got) != "[[4711 10 urgente] [4711 20 ok]]" {
		t.Errorf("SAP: %v %v %v", got, found, err)
	}
}
