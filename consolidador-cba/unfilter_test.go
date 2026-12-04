package main

import (
	"archive/zip"
	"bytes"
	"io"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// partOf reads one part of an .xlsx.
func partOf(t *testing.T, p, name string) string {
	t.Helper()
	zr, err := zip.OpenReader(p)
	if err != nil {
		t.Fatal(err)
	}
	defer zr.Close()
	for _, f := range zr.File {
		if f.Name == name {
			rc, _ := f.Open()
			b, _ := io.ReadAll(rc)
			rc.Close()
			return string(b)
		}
	}
	return ""
}

// filtrar deixa a aba filtrada como o Excel deixa: o filtro com uma condição e as linhas escondidas por ele.
func filtrar(t *testing.T, p, sheet, ref, col, expr string, hide ...int) {
	t.Helper()
	f, err := excelize.OpenFile(p)
	if err != nil {
		t.Fatal(err)
	}
	if err := f.AutoFilter(sheet, ref, []excelize.AutoFilterOptions{{Column: col, Expression: expr}}); err != nil {
		t.Fatal(err)
	}
	for _, r := range hide {
		f.SetRowVisible(sheet, r, false)
	}
	if err := f.Save(); err != nil {
		t.Fatal(err)
	}
	f.Close()
}

func TestPlanilhaFiltradaPerdeOFiltroAoGravar(t *testing.T) {
	path := filepath.Join(t.TempDir(), "Consolidado_CBA.xlsx")
	if _, err := writePlanilha(path, gravarReq{Columns: cols, Rows: [][]any{
		row(1.0, 10.0, "jun.xlsx", "1"), row(2.0, 10.0, "jun.xlsx", "2"), row(3.0, 10.0, "jun.xlsx", "3"),
	}}, false); err != nil {
		t.Fatal(err)
	}
	filtrar(t, path, dataSheet, "A1:F4", "A", "x == 1", 3, 4)
	if s := partOf(t, path, "xl/worksheets/sheet1.xml"); !strings.Contains(s, "filterColumn") || !hiddenAttr.MatchString(s) {
		t.Fatalf("o teste não deixou a planilha filtrada: %s", s)
	}
	if info, _ := readPlanilha(path); info.Rows != 3 {
		t.Fatalf("leitura da planilha filtrada: %d itens, esperava 3 (as escondidas também)", info.Rows)
	}

	res, err := writePlanilha(path, gravarReq{Columns: cols, Rows: [][]any{row(4.0, 10.0, "jul.xlsx", "4")}}, false)
	if err != nil || res.Added != 1 {
		t.Fatalf("gravar: %+v %v", res, err)
	}
	if !strings.Contains(res.Unfiltered, "estava filtrada") || !strings.Contains(res.Unfiltered, dataSheet) {
		t.Errorf("aviso do filtro = %q", res.Unfiltered)
	}
	s := partOf(t, path, "xl/worksheets/sheet1.xml")
	if strings.Contains(s, "filterColumn") || hiddenAttr.MatchString(s) || filterMode.MatchString(s) {
		t.Errorf("o filtro ficou na planilha: %s", s)
	}
	if !strings.Contains(s, "<autoFilter") {
		t.Errorf("os botões de filtro do cabeçalho sumiram")
	}
	if info, _ := readPlanilha(path); info.Rows != 4 {
		t.Errorf("planilha tem %d itens, esperava 4", info.Rows)
	}

	// Sem filtro: nada a dizer.
	res, err = writePlanilha(path, gravarReq{Columns: cols, Rows: [][]any{row(5.0, 10.0, "jul.xlsx", "5")}}, false)
	if err != nil || res.Unfiltered != "" {
		t.Errorf("sem filtro: %+v %v", res, err)
	}
}

func TestListaFiltradaLidaInteira(t *testing.T) {
	p := listaComAbas(t, []string{"BoQ"})
	g0, err := readGrid(p, "")
	if err != nil {
		t.Fatal(err)
	}
	if g0.Note != "" {
		t.Fatalf("sem filtro, aviso %q", g0.Note)
	}
	last := len(g0.Rows)
	filtrar(t, p, "BoQ", "A1:C"+strconv.Itoa(last), "A", "x == 1", last)
	g, err := readGrid(p, "")
	if err != nil {
		t.Fatal(err)
	}
	if len(g.Rows) != last {
		t.Errorf("lidas %d linhas, esperava %d (a escondida também)", len(g.Rows), last)
	}
	if !strings.Contains(g.Note, `"BoQ" estava filtrada`) || !strings.Contains(g.Note, "1 linha escondida") {
		t.Errorf("aviso = %q", g.Note)
	}
	before, _ := os.ReadFile(p)
	readGrid(p, "")
	if after, _ := os.ReadFile(p); !bytes.Equal(before, after) {
		t.Errorf("a leitura mudou o arquivo")
	}
}

func TestFiltroDeTabelaSai(t *testing.T) {
	p := filepath.Join(t.TempDir(), "tabela.xlsx")
	f := excelize.NewFile()
	for i, v := range []string{"Sales Doc.", "Item", "1", "10", "2", "20", "3", "30"} {
		c, _ := excelize.CoordinatesToCellName(i%2+1, i/2+1)
		f.SetCellValue("Sheet1", c, v)
	}
	if err := f.AddTable("Sheet1", &excelize.Table{Range: "A1:B4", Name: "Dados"}); err != nil {
		t.Fatal(err)
	}
	f.SetRowVisible("Sheet1", 3, false)
	f.SaveAs(p)
	f.Close()
	// O filtro da tabela, como o Excel grava.
	data, _ := os.ReadFile(p)
	data = rewritePart(t, data, "xl/tables/table1.xml", func(s string) string {
		return strings.Replace(s, `<autoFilter ref="A1:B4"></autoFilter>`, `<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="1"/><filter val="3"/></filters></filterColumn></autoFilter>`, 1)
	})
	clean, names, err := unfilterBook(data)
	if err != nil || strings.Join(names, ",") != "Sheet1" {
		t.Fatalf("unfilterBook: %v %v", names, err)
	}
	os.WriteFile(p, clean, 0o644)
	if s := partOf(t, p, "xl/tables/table1.xml"); strings.Contains(s, "filterColumn") || !strings.Contains(s, "autoFilter") {
		t.Errorf("tabela: %s", s)
	}
	if s := partOf(t, p, "xl/worksheets/sheet1.xml"); hiddenAttr.MatchString(s) {
		t.Errorf("a linha continua escondida: %s", s)
	}
	if g, err := excelize.OpenFile(p); err != nil {
		t.Errorf("o Excel não abriria: %v", err)
	} else {
		g.Close()
	}
}

func rewritePart(t *testing.T, data []byte, name string, fn func(string) string) []byte {
	t.Helper()
	zr, _ := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	found := false
	for _, f := range zr.File {
		rc, _ := f.Open()
		b, _ := io.ReadAll(rc)
		rc.Close()
		if f.Name == name {
			found = true
			s := fn(string(b))
			if s == string(b) {
				t.Fatalf("%s não mudou: %s", name, s)
			}
			b = []byte(s)
		}
		w, _ := zw.Create(f.Name)
		w.Write(b)
	}
	zw.Close()
	if !found {
		t.Fatalf("sem %s", name)
	}
	return buf.Bytes()
}

func TestSapFiltradoLidoInteiro(t *testing.T) {
	path := dataBook(t, map[string][][]any{"Data": {
		{"Sales Doc.", "Item", "Internal char no.", "Val from"},
		{1, 10, "AT_A", 2}, {1, 10, "AT_B", 3}, {2, 10, "AT_A", 4},
	}}, "Data")
	filtrar(t, path, "Data", "A1:D4", "A", "x == 1", 4)
	tb, err := readDataSheet(path, "Data")
	if err != nil {
		t.Fatal(err)
	}
	if _, rows, note := decoded(t, tb); len(rows) != 3 || !strings.Contains(note, `"Data" estava filtrada`) || !strings.Contains(note, "1 linha escondida") {
		t.Errorf("rows %v, note %q", rows, note)
	}
}
