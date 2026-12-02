package main

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func writeBook(t *testing.T, p string, sheets map[string][][]any) {
	t.Helper()
	f := excelize.NewFile()
	first := true
	for name, rows := range sheets {
		if first {
			f.SetSheetName("Sheet1", name)
			first = false
		} else {
			f.NewSheet(name)
		}
		for i, r := range rows {
			f.SetSheetRow(name, cellName(1, i+1), &r)
		}
	}
	if err := f.SaveAs(p); err != nil {
		t.Fatal(err)
	}
}

func readBook(t *testing.T, p, sheet string) [][]string {
	t.Helper()
	f, err := excelize.OpenFile(p)
	if err != nil {
		t.Fatal(err)
	}
	defer f.Close()
	rows, _ := f.GetRows(sheet, excelize.Options{RawCellValue: true})
	return rows
}

func TestExcluirSapEPlanilha(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "BR10_06.xlsx")
	head := []any{"Sales Doc.", "Item", "Material", "Order Quantity", "Internal char no.", "Characteristic Value", "Val from"}
	writeBook(t, src, map[string][][]any{"Data": {head,
		{4711, 10, "M1", 2, "AT_MCP2_PIT_M", nil, 60},
		{4711, 10, "M1", 2, "AT_MCP2_MOD_LEN_M", nil, 1000},
		{4711, 20, "M2", 1, "AT_MCP2_PIT_M", nil, 90},
		{900, 10, "M3", 1, "AT_MCP2_PIT_M", nil, 72},
	}})
	pl := filepath.Join(dir, "Consolidado_CBA.xlsx")
	cols := []string{"Sales Doc.", "Item", "Arquivo Origem", "Material", "AT_MCP2_PIT_M", "AT_MCP2_MOD_LEN_M"}
	if _, err := writePlanilha(pl, gravarReq{Columns: cols, Rows: [][]any{
		{4711.0, 10.0, "BR10_06.xlsx", "M1", "60", "1000"}, {4711.0, 20.0, "BR10_06.xlsx", "M2", "90", nil}, {900.0, 10.0, "BR10_06.xlsx", "M3", "72", nil},
	}}, false); err != nil {
		t.Fatal(err)
	}
	copies := filepath.Join(dir, "copias")
	no := false
	base := excluirReq{Kind: "sap", Sheet: "Data", Planilha: pl, Copies: copies, Backup: &no}

	// a célula: a linha da característica do item sai da aba Data, e a célula fica em branco na planilha
	req := base
	req.What, req.Column = "cell", "AT_MCP2_PIT_M"
	req.Items = []excluirItem{{File: src, Doc: 4711, Item: 10, Key: "4711|10"}}
	out, err := excluir(req)
	if err != nil || len(out.Files) != 1 || out.Planilha != 1 || out.Copies != copies {
		t.Fatalf("célula: %+v %v", out, err)
	}
	if rows := readBook(t, src, "Data"); len(rows) != 4 || rows[1][4] != "AT_MCP2_MOD_LEN_M" {
		t.Errorf("aba Data depois da célula: %v", rows)
	}
	if _, err := os.Stat(filepath.Join(copies, "BR10_06.xlsx")); err != nil {
		t.Errorf("sem a cópia de antes: %v", err)
	}
	info, _ := readPlanilha(pl)
	at := indexCanon(info.Header, "AT_MCP2_PIT_M")
	if rows := readBook(t, pl, info.Sheet); cell(rows[info.HeaderRow], at) != "" || cell(rows[info.HeaderRow+1], at) != "90" {
		t.Errorf("planilha depois da célula: %v", rows)
	}

	// a linha: todas as linhas do item saem da aba Data e da planilha
	req = base
	req.What = "row"
	req.Items = []excluirItem{{File: src, Doc: 900, Item: 10, Key: "900|10"}}
	if out, err = excluir(req); err != nil || out.Planilha != 1 {
		t.Fatalf("linha: %+v %v", out, err)
	}
	if rows := readBook(t, src, "Data"); len(rows) != 3 {
		t.Errorf("aba Data depois da linha: %v", rows)
	}
	if info, _ = readPlanilha(pl); info.Rows != 2 || info.Keys["900|10"] != "" {
		t.Errorf("planilha depois da linha: %+v", info.Keys)
	}

	// a coluna: a característica sai de todos os itens; na planilha, a coluna sai
	req = base
	req.What, req.Column, req.Files = "column", "AT_MCP2_PIT_M", []string{src}
	if out, err = excluir(req); err != nil || out.Planilha != 1 {
		t.Fatalf("coluna: %+v %v", out, err)
	}
	if rows := readBook(t, src, "Data"); len(rows) != 2 || rows[1][4] != "AT_MCP2_MOD_LEN_M" {
		t.Errorf("aba Data depois da coluna: %v", rows)
	}
	if info, _ = readPlanilha(pl); indexCanon(info.Header, "AT_MCP2_PIT_M") >= 0 {
		t.Errorf("a coluna ficou na planilha: %v", info.Header)
	}

	// uma coluna da própria aba (Material): o valor fica em branco; Sales Doc. não se exclui
	req = base
	req.What, req.Column = "cell", "Material"
	req.Items = []excluirItem{{File: src, Doc: 4711, Item: 10, Key: "4711|10"}}
	if _, err = excluir(req); err != nil {
		t.Fatal(err)
	}
	if rows := readBook(t, src, "Data"); cell(rows[1], 2) != "" || len(rows) != 2 {
		t.Errorf("Material não ficou em branco: %v", rows)
	}
	req.Column = "Sales Doc."
	if _, err = excluir(req); err != errKeyColumn {
		t.Errorf("Sales Doc. foi excluída: %v", err)
	}
}

func TestExcluirListaBoQ(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "Obra_Sales_BoQ_List_R15_REV01.xlsx")
	writeBook(t, src, map[string][][]any{"BoQ": {
		{"Order Date:", 46240},
		{"Layout Position Number", "SAP POS Number", "SAP Material Number", "Qty of Modules", "Module Length (ML)", "Pitch (P)"},
		{"CC-10", 10, "AT-RM8310-E2", 1, 780, 60},
		{"CC-20", 20, "AT-RM8340-E1", 2, 660, 90},
		{"CC-20b", 20, "AT-RM8340-E1", 0, 660, 90},
	}})
	base := excluirReq{Kind: "boq"}
	req := base
	req.What, req.Column, req.Source = "cell", "AT_MCP2_PIT_M", "Pitch (P)"
	req.Items = []excluirItem{{File: src, Item: 20}}
	if out, err := excluir(req); err != nil || len(out.Files) != 1 {
		t.Fatalf("célula: %+v %v", out, err)
	}
	rows := readBook(t, src, "BoQ")
	if cell(rows[3], 5) != "" || cell(rows[4], 5) != "" || cell(rows[2], 5) != "60" {
		t.Errorf("Pitch das linhas da posição 20: %v", rows)
	}
	req = base
	req.What = "row"
	req.Items = []excluirItem{{File: src, Item: 20}}
	if _, err := excluir(req); err != nil {
		t.Fatal(err)
	}
	if rows = readBook(t, src, "BoQ"); len(rows) != 3 {
		t.Errorf("a posição 20 ficou: %v", rows)
	}
	req = base
	req.What, req.Column, req.Source, req.Files = "column", "AT_MCP2_MOD_LEN_M", "Module Length (ML)", []string{src}
	if _, err := excluir(req); err != nil {
		t.Fatal(err)
	}
	if rows = readBook(t, src, "BoQ"); len(rows[1]) != 5 || rows[1][4] != "Pitch (P)" {
		t.Errorf("a coluna Module Length ficou: %v", rows[1])
	}
}

func TestExcluirVariasDeUmaVez(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "BR10_07.xlsx")
	head := []any{"Sales Doc.", "Item", "Material", "Internal char no.", "Characteristic Value", "Val from"}
	writeBook(t, src, map[string][][]any{"Data": {head,
		{1, 10, "M1", "AT_MCP2_PIT_M", nil, 60}, {1, 10, "M1", "AT_MCP2_BTF_LEN_M", nil, 420},
		{1, 20, "M2", "AT_MCP2_PIT_M", nil, 90}, {2, 10, "M3", "AT_MCP2_PIT_M", nil, 72}, {3, 10, "M4", "AT_MCP2_PIT_M", nil, 60},
	}})
	copies := filepath.Join(dir, "copias")
	req := excluirReq{Kind: "sap", Sheet: "Data", Copies: copies, Ops: []excluirOp{
		{What: "column", Column: "AT_MCP2_BTF_LEN_M", Files: []string{src}},
		{What: "row", Items: []excluirItem{{File: src, Doc: 2, Item: 10}, {File: src, Doc: 3, Item: 10}}},
		{What: "cell", Column: "AT_MCP2_PIT_M", Items: []excluirItem{{File: src, Doc: 1, Item: 20}}},
	}}
	out, err := excluir(req)
	if err != nil || len(out.Files) != 1 {
		t.Fatalf("%+v %v", out, err)
	}
	rows := readBook(t, src, "Data")
	if len(rows) != 2 || rows[1][3] != "AT_MCP2_PIT_M" || cell(rows[1], 1) != "10" {
		t.Errorf("sobrou: %v", rows)
	}
	if entries, _ := os.ReadDir(copies); len(entries) != 1 {
		t.Errorf("uma cópia por arquivo: %v", entries)
	}
}

// Um caminho com mais de 207 caracteres (lista BoQ de nome longo numa pasta funda do Y:): o excelize recusaria
// salvar com SaveAs; a exclusão e a planilha gravam assim mesmo.
func TestExcluirCaminhoLongo(t *testing.T) {
	dir := filepath.Join(t.TempDir(), strings.Repeat("BR10 IndustrialEngineering Public 03-ApplicationEngineering ", 2), "Dashboard 2026", "DadosBoQ")
	if err := os.MkdirAll(dir, 0o755); err != nil {
		t.Fatal(err)
	}
	src := filepath.Join(dir, "260617_102732f.bignardi Sales BoQ List R15 - transportadores monofinger sook.xlsm")
	if len(src) <= excelize.MaxFilePathLength {
		t.Fatalf("o caminho do teste precisa passar de %d: %d", excelize.MaxFilePathLength, len(src))
	}
	writeBook(t, filepath.Join(t.TempDir(), "x.xlsx"), map[string][][]any{"BoQ": {{"SAP POS Number"}}}) // aquece
	f := excelize.NewFile()
	f.SetSheetName("Sheet1", "BoQ")
	for i, r := range [][]any{{"Order Date:", 46240}, {"SAP POS Number", "SAP Material Number", "Pitch (P)"}, {10, "AT-1", 60}, {20, "AT-2", 90}} {
		f.SetSheetRow("BoQ", cellName(1, i+1), &r)
	}
	if err := saveBook(f, src); err != nil {
		t.Fatal(err)
	}
	pl := filepath.Join(dir, strings.Repeat("Consolidado ", 6)+".xlsx")
	if _, err := writePlanilha(pl, gravarReq{Columns: []string{"Sales Doc.", "Item", "Arquivo Origem", "AT_MCP2_PIT_M"},
		Rows: [][]any{{nil, 10.0, filepath.Base(src), "60"}, {nil, 20.0, filepath.Base(src), "90"}}}, true); err != nil {
		t.Fatalf("gravar com caminho longo: %v", err)
	}
	key := itemKey(nil, 20, filepath.Base(src))
	out, err := excluir(excluirReq{Kind: "boq", Planilha: pl, Copies: filepath.Join(dir, "copias"), Ops: []excluirOp{
		{What: "row", Items: []excluirItem{{File: src, Item: 20, Key: key}}}}})
	if err != nil || len(out.Files) != 1 || out.Planilha != 1 {
		t.Fatalf("excluir com caminho longo: %+v %v", out, err)
	}
	g, err := readGrid(src, "")
	if err != nil || len(g.Rows) != 3 {
		t.Errorf("a posição 20 ficou: %v %v", g, err)
	}
	if info, _ := readPlanilha(pl); info.Rows != 1 {
		t.Errorf("planilha: %d linhas", info.Rows)
	}
}
