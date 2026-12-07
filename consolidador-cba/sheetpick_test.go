package main

import (
	"strings"
	"testing"
)

func TestAbaEscolhidaERegras(t *testing.T) {
	sap := [][]any{{"Sales Doc.", "Item", "Internal char no.", "Val from"}, {1, 10, "AT_A", 2}}
	outra := [][]any{{"Sales Doc.", "Item", "Internal char no.", "Val from"}, {2, 20, "AT_B", 3}, {3, 30, "AT_B", 4}}
	p := livro(t, "jun.xlsx", []string{"Capa", "Data", "Junho_corrigido"}, map[string][][]any{"Capa": {{"Relatório"}}, "Data": sap, "Junho_corrigido": outra})
	rows := func(spec sheetSpec) (int, string) {
		tb, err := readDataSheet(p, "Data", spec)
		if err != nil {
			t.Fatal(err)
		}
		return tb.rows(), tb.note
	}
	if n, note := rows(sheetSpec{}); n != 1 || note != "" {
		t.Errorf("padrão: %d %q", n, note)
	}
	if n, note := rows(sheetSpec{Pick: "junho_corrigido"}); n != 2 || !strings.Contains(note, `Lida a aba "Junho_corrigido", escolhida para este arquivo.`) {
		t.Errorf("escolhida: %d %q", n, note)
	}
	if n, note := rows(sheetSpec{Rules: []SheetRule{{Kind: "nome", Text: "Outra"}, {Kind: "termina", Text: "CORRIGIDO"}}}); n != 2 || !strings.Contains(note, `pela regra 2: o nome da aba termina com "CORRIGIDO"`) {
		t.Errorf("regra: %d %q", n, note)
	}
	if n, note := rows(sheetSpec{Pick: "Sumiu"}); n != 1 || !strings.Contains(note, `A aba escolhida para este arquivo ("Sumiu") não existe mais nele`) {
		t.Errorf("escolhida que sumiu: %d %q", n, note)
	}
	tb, _ := readDataSheet(p, "Data", sheetSpec{Rules: []SheetRule{{Kind: "ultima"}}})
	if strings.Join(tb.sheets, ",") != "Capa,Data,Junho_corrigido" || tb.sheet != "Junho_corrigido" || !strings.HasPrefix(tb.why, "regra 1") {
		t.Errorf("abas = %v, lida %q (%q)", tb.sheets, tb.sheet, tb.why)
	}

	// Listas BoQ: a regra vem antes do padrão (a protegida, a BoQ_Grouped...); "coluna" acha pela célula.
	head := []any{"Layout Position Number", "SAP POS Number", "Qty of Modules"}
	lista := livro(t, "Obra_Sales_BoQ_List_R15_REV01.xlsx", []string{"BoQ", "Revisada"}, map[string][][]any{
		"BoQ": {head, {"CC-10", 10, 1}}, "Revisada": {{"Notas"}, head, {"CC-10", 10, 5}, {"CC-20", 20, 1}}})
	g, err := readGrid(lista, "", sheetSpec{Rules: []SheetRule{{Kind: "contem", Text: "revis"}}})
	if err != nil || g.Sheet != "Revisada" || !strings.HasPrefix(g.Reason, "regra 1") || strings.Join(g.Sheets, ",") != "BoQ,Revisada" {
		t.Errorf("BoQ pela regra: %+v %v", g, err)
	}
	if g, _ := readGrid(lista, "", sheetSpec{}); g.Sheet != "BoQ" {
		t.Errorf("BoQ padrão: %s", g.Sheet)
	}
	if g, _ := readGrid(lista, "", sheetSpec{Rules: []SheetRule{{Kind: "coluna", Text: "Notas"}}}); g.Sheet != "Revisada" {
		t.Errorf("BoQ pela coluna: %s", g.Sheet)
	}
}
