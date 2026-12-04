package main

import (
	"encoding/json"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

// boqBook makes a Sales BoQ List like the real ones: the order data at the top (the value to the right of its label),
// the header in row 5, the units in row 6 and the items from row 7.
func boqBook(t *testing.T, dir, name string, orderDate any, items [][]any) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	f.SetSheetName("Sheet1", "BoQ")
	f.NewSheet("Sheet1")
	set := func(cell string, v any) {
		if err := f.SetCellValue("BoQ", cell, v); err != nil {
			t.Fatal(err)
		}
	}
	set("A1", "#VALUE!")
	set("F1", "Updated")
	set("G1", 46261) // 27/08/2026
	set("E2", "Ordernumber:")
	set("L2", "Order Date:")
	if orderDate != nil {
		set("M2", orderDate)
	}
	set("L3", "Delivery Date:")
	set("O3", "SU Order No: \nführende SAP-Nr.:")
	head := []any{"Layout Position Number", "SAP POS Number", "SAP Material \nNumber", "Qty of Modules", "Module Length (ML)",
		"Pitch (P)", "Motor Power (Main Drive)", "Pitch (P) of the Master Conveyor"}
	f.SetSheetRow("BoQ", "A5", &head)
	units := []any{nil, nil, nil, nil, " [mm]", " [mm]", " [kW]"}
	f.SetSheetRow("BoQ", "A6", &units)
	for i, r := range items {
		cell, _ := excelize.CoordinatesToCellName(1, 7+i)
		f.SetSheetRow("BoQ", cell, &r)
	}
	p := filepath.Join(dir, name)
	if err := f.SaveAs(p); err != nil {
		t.Fatal(err)
	}
	return p
}

func TestLeituraDaListaBoQ(t *testing.T) {
	p := boqBook(t, t.TempDir(), "Lista_Sales_BoQ_List_R15_REV03.xlsm", "7/2/2026", [][]any{
		{"CC-0440", 10, "AT-RM8310-E2", 1, 780, 60, 0.035},
		{"CC-0500", 20, "AT-RM8340-E1", 2, 1110, 60, 0.035},
	})
	g, err := readGrid(p, "boq")
	if err != nil {
		t.Fatal(err)
	}
	if g.Sheet != "BoQ" || len(g.Rows) != 8 {
		t.Fatalf("aba %q com %d linhas", g.Sheet, len(g.Rows))
	}
	if got := g.Rows[1]; len(got) != 13 || got[11] != "Order Date:" || got[12] != "7/2/2026" {
		t.Errorf("linha 2 = %#v", got)
	}
	if len(g.Rows[3]) != 0 {
		t.Errorf("linha 4 vazia veio como %#v", g.Rows[3])
	}
	if got := g.Rows[7]; got[1] != 20.0 || got[2] != "AT-RM8340-E1" || got[6] != 0.035 {
		t.Errorf("linha 8 = %#v", got)
	}
	if _, err := readGrid(p, "Data"); !isFileProblem(err) || !strings.Contains(err.Error(), `Não tem a aba "Data". Abas do arquivo: BoQ, Sheet1.`) {
		t.Errorf("aba que não existe: %v", err)
	}
}

func TestChaveDaListaBoQ(t *testing.T) {
	rev3 := "261112_172018C.Santos_Sales_BoQ_List_R15_REV03.xlsm"
	for _, c := range []struct {
		doc, item, origin any
		want              string
	}{
		{nil, 10.0, rev3, "boq:261112_172018c.santos_sales_boq_list|10"},
		{"", "010", `Y:\Listas\261112_172018C.Santos_Sales_BoQ_List_R16 Rev04.xlsm`, "boq:261112_172018c.santos_sales_boq_list|10"},
		{"0005940235", 10.0, rev3, "5940235|10"}, // with the order number, the same key as the SAP
		{nil, 10.0, "", "|10"},
		{nil, nil, rev3, ""},
	} {
		if got := itemKey(c.doc, c.item, c.origin); got != c.want {
			t.Errorf("itemKey(%v, %v, %v) = %q, want %q", c.doc, c.item, c.origin, got, c.want)
		}
	}
}

// Columns as the window sends them for the BoQ (Sales Doc. empty) and the SAP.
var boqCols = []string{"Sales Doc.", "Item", "Created On", "Arquivo Origem", "AT_MCP2_MOD_LEN_M", "AT_MCP2_PIT_M", "Length"}

func TestGravarListaBoQSemDuplicar(t *testing.T) {
	path := filepath.Join(t.TempDir(), "Consolidado_CBA.xlsx")
	rev3, rev4 := "Obra_Sales_BoQ_List_R15_REV03.xlsm", "Obra_Sales_BoQ_List_R15_REV04.xlsm"
	key := func(item float64) string { return itemKey(nil, item, rev3) }
	gravar := func(req gravarReq) gravarResult {
		t.Helper()
		req.Columns = boqCols
		res, err := writePlanilha(path, req, false)
		if err != nil {
			t.Fatal(err)
		}
		return res
	}

	// 1. a lista entra, sem número do pedido
	res := gravar(gravarReq{Rows: [][]any{{nil, 10.0, 46240.0, rev3, "780", "60", 0.78}, {nil, 20.0, 46240.0, rev3, "1110", nil, 2.22}}})
	if res.Added != 2 {
		t.Fatalf("primeira gravação: %+v", res)
	}
	// 2. a mesma lista de novo: nada novo; o item 20 ganha o Pitch que não tinha
	res = gravar(gravarReq{Rows: [][]any{{nil, 10.0, 46240.0, rev3, "780", "60", 0.78}, {nil, 20.0, 46240.0, rev3, "1110", "72", 2.22}}})
	if res.Added != 0 || res.Completed != 1 || res.Skipped != 1 {
		t.Fatalf("mesma lista de novo: %+v", res)
	}
	// 3. a REV04 por cima (over): o comprimento muda; o que a REV04 não tem (Pitch do item 10) fica
	res = gravar(gravarReq{Over: []string{key(10)}, Rows: [][]any{{nil, 10.0, 46240.0, rev4, "900", nil, 0.9}}})
	if res.Added != 0 || res.Updated != 1 {
		t.Fatalf("REV04: %+v", res)
	}
	info, err := readPlanilha(path)
	if err != nil || info.Rows != 2 || info.Keys[key(10)] != rev4 || info.Keys[key(20)] != rev3 {
		t.Fatalf("depois da REV04: %+v %v", info, err)
	}
	f, _ := excelize.OpenFile(path)
	rows, _ := f.GetRows(dataSheet)
	f.Close()
	if got := strings.Join(rows[1], ";"); got != ";10;06/08/2026;"+rev4+";900;60;0.9" {
		t.Errorf("item 10 = %q", got)
	}
	if got := strings.Join(rows[2], ";"); got != ";20;06/08/2026;"+rev3+";1110;72;2.22" {
		t.Errorf("item 20 = %q", got)
	}

	// 4. Regravar com keep: o item que veio do SAP só é completado, mesmo regravando
	sap := []any{4711.0, 10.0, 46200.0, "BR10_06.xlsx", "500", nil, nil}
	gravar(gravarReq{Rows: [][]any{sap}})
	res = gravar(gravarReq{Replace: true, Keep: []string{"4711|10"}, Rows: [][]any{{4711.0, 10.0, 46240.0, rev3, "999", "60", 1.0}}})
	if res.Updated != 0 || res.Completed != 1 {
		t.Fatalf("lista por cima do SAP: %+v", res)
	}
	f, _ = excelize.OpenFile(path)
	rows, _ = f.GetRows(dataSheet)
	f.Close()
	if got := strings.Join(rows[3], ";"); got != "4711;10;27/06/2026;BR10_06.xlsx;500;60;1" {
		t.Errorf("item do SAP = %q", got)
	}
	if len(rows) != 4 {
		t.Errorf("%d linhas, esperava 3 itens: %q", len(rows)-1, rows)
	}

	// 5. Regravar o SAP por cima de um item de uma lista com o número do pedido (over): o que só a lista tinha (o Pitch) fica
	gravar(gravarReq{Rows: [][]any{{5000.0, 10.0, 46240.0, rev3, "780", "60", 0.78}}})
	res = gravar(gravarReq{Replace: true, Over: []string{"5000|10"}, Rows: [][]any{{5000.0, 10.0, 46250.0, "BR10_07.xlsx", "1200", nil, 1.2}}})
	if res.Updated != 1 || res.Added != 0 {
		t.Fatalf("SAP por cima da lista: %+v", res)
	}
	f, _ = excelize.OpenFile(path)
	rows, _ = f.GetRows(dataSheet)
	f.Close()
	if got := strings.Join(rows[4], ";"); got != "5000;10;16/08/2026;BR10_07.xlsx;1200;60;1.2" {
		t.Errorf("item da lista depois do SAP = %q", got)
	}
}

func TestEndpointDaListaBoQ(t *testing.T) {
	sapDir, boqDir := t.TempDir(), t.TempDir()
	boqBook(t, boqDir, "Obra_Sales_BoQ_List_R15_REV01.xlsm", 46240, [][]any{{"CC-1", 10, "AT-RM", 1, 780, 60, 0.035}})
	a, h := newTestApp(t, &fakeDesk{})
	a.saveConfig(Config{Folder: sapDir})

	w := do(h, a, "GET", "/api/scan?kind=boq&path="+boqDir, nil, true)
	var scan scanResult
	if err := json.Unmarshal(w.Body.Bytes(), &scan); err != nil || len(scan.Files) != 1 {
		t.Fatalf("scan = %d %s", w.Code, w.Body.String())
	}
	if c := a.config(); c.BoqFolder != boqDir || c.Folder != sapDir {
		t.Errorf("pastas depois de ler a de listas: %+v", c)
	}
	w = do(h, a, "GET", "/api/grid?id="+scan.Files[0].ID+"&sheet=BoQ", nil, true)
	var g sheetGrid
	if err := json.Unmarshal(w.Body.Bytes(), &g); err != nil || g.Sheet != "BoQ" || len(g.Rows) != 7 || g.Rows[1][12] != 46240.0 {
		t.Errorf("grid = %d %s", w.Code, w.Body.String())
	}
	if w := do(h, a, "GET", "/api/grid?id="+scan.Files[0].ID+"&sheet=Data", nil, true); !strings.Contains(w.Body.String(), `"problem":"Não tem a aba \"Data\"`) {
		t.Errorf("aba que não existe = %s", w.Body.String())
	}
	// the BoQ folder is kept when the page saves its settings, as the SAP one
	if w := do(h, a, "PUT", "/api/config", strings.NewReader(`{"kind":"boq","sheet":"Data"}`), true); w.Code != 200 {
		t.Fatalf("put config: %d", w.Code)
	}
	if c := a.config(); c.BoqFolder != boqDir || c.Folder != sapDir || c.Kind != "boq" {
		t.Errorf("config = %+v", c)
	}
	if w := do(h, a, "GET", "/api/scan?kind=boq", nil, true); w.Code != 200 || !strings.Contains(w.Body.String(), "REV01") {
		t.Errorf("scan sem caminho = %d %s", w.Code, w.Body.String())
	}
}

func TestListaDeColunasDeCadaProcesso(t *testing.T) {
	a, h := newTestApp(t, &fakeDesk{})
	body := `{"columns":["Sales Doc.","Item","AT_MCP2_PIT_M"],"hidden":["AT_X"],"boqColumns":["Item","System Type"],"boqHidden":["Pitch (P)"]}`
	if w := do(h, a, "PUT", "/api/config", strings.NewReader(body), true); w.Code != 200 {
		t.Fatalf("put: %d %s", w.Code, w.Body.String())
	}
	c := newApp(a.host, a.cfgPath, &fakeDesk{}).config() // lido de novo do arquivo, como na próxima abertura
	if strings.Join(c.Columns, ",") != "Sales Doc.,Item,AT_MCP2_PIT_M" || strings.Join(c.Hidden, ",") != "AT_X" || strings.Join(c.BoqColumns, ",") != "Item,System Type" || strings.Join(c.BoqHidden, ",") != "Pitch (P)" {
		t.Errorf("config = %+v", c)
	}
}

// listaComAbas makes a BoQ list with the given sheets, in order; each sheet gets the header and one item whose material
// is the sheet's name, so the test sees which one was read. protect lists the sheets with the padlock.
func listaComAbas(t *testing.T, names []string, protect ...string) string {
	t.Helper()
	f := excelize.NewFile()
	defer f.Close()
	for i, name := range names {
		if i == 0 {
			f.SetSheetName("Sheet1", name)
		} else {
			f.NewSheet(name)
		}
		if strings.HasPrefix(name, "Sheet") {
			continue // sem a coluna SAP POS Number
		}
		f.SetCellValue(name, "L2", "Order Date:")
		if strings.Contains(name, "Grouped") {
			f.SetCellValue(name, "M2", 46205) // 02/07/2026
		}
		head := []any{"Layout Position Number", "SAP POS Number", "SAP Material \nNumber", "Qty of Modules"}
		f.SetSheetRow(name, "A5", &head)
		row := []any{"A-1", 10, name, 1}
		f.SetSheetRow(name, "A7", &row)
	}
	for _, name := range protect {
		if err := f.ProtectSheet(name, &excelize.SheetProtectionOptions{Password: "x"}); err != nil {
			t.Fatal(err)
		}
	}
	p := filepath.Join(t.TempDir(), "lista.xlsm")
	if err := f.SaveAs(p); err != nil {
		t.Fatal(err)
	}
	return p
}

func TestAbaDaListaBoQ(t *testing.T) {
	for _, c := range []struct {
		names, protect []string
		want, reason   string
	}{
		{[]string{"BoQ", "Sheet1"}, []string{"BoQ"}, "BoQ", "protegida"},
		{[]string{"Sheet2", "BoQ_Grouped_02072026 145339", "Sheet1", "BoQ", "BoQ_Checked_02072026 145008"}, nil, "BoQ_Grouped_02072026 145339", "agrupada"},
		{[]string{"BoQ_Grouped_01072026 090000", "BoQ_Grouped_02072026 080000", "BoQ"}, nil, "BoQ_Grouped_02072026 080000", "agrupada"},
		{[]string{"BoQ_Grouped_02072026 145339", "BoQ"}, []string{"BoQ"}, "BoQ", "protegida"},
		{[]string{"Sheet1", "BoQ"}, nil, "BoQ", "BoQ"},
		{[]string{"Sheet1", "Lista"}, []string{"Sheet1"}, "Lista", ""}, // a protegida sem SAP POS Number não conta
	} {
		g, err := readGrid(listaComAbas(t, c.names, c.protect...), "")
		if err != nil {
			t.Fatalf("%v: %v", c.names, err)
		}
		if g.Sheet != c.want || g.Reason != c.reason || g.Rows[6][2] != c.want {
			t.Errorf("%v (cadeado em %v): leu %q (%q), material %v; queria %q (%q)", c.names, c.protect, g.Sheet, g.Reason, g.Rows[6][2], c.want, c.reason)
		}
		if len(g.Tops) != len(c.names)-1 {
			t.Errorf("%v: %d abas no Tops", c.names, len(g.Tops))
		}
	}
	// a Order Date das outras abas vai junto, para quando a lida não tem
	g, _ := readGrid(listaComAbas(t, []string{"BoQ_Grouped_02072026 145339", "BoQ"}, "BoQ"), "")
	if g.Tops[0].Sheet != "BoQ_Grouped_02072026 145339" || len(g.Tops[0].Rows) < 2 || g.Tops[0].Rows[1][12] != 46205.0 {
		t.Errorf("Tops = %+v", g.Tops)
	}
	if _, err := readGrid(listaComAbas(t, []string{"Sheet1", "Sheet2"}), ""); !isFileProblem(err) || !strings.Contains(err.Error(), `Nenhuma aba tem a coluna "SAP POS Number"`) {
		t.Errorf("sem lista: %v", err)
	}
}
