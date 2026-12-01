package main

import (
	"bytes"
	"os"
	"path/filepath"
	"testing"
)

func TestConferirSemGravar(t *testing.T) {
	path := filepath.Join(t.TempDir(), "Consolidado_CBA.xlsx")
	cols := []string{"Sales Doc.", "Item", "Arquivo Origem", "Order Quantity", "AT_MCP2_PIT_M", "Obs"}

	// sem planilha ainda: antes vazio, depois com o que Gravar criaria; nada é criado
	out, err := conferir(path, gravarReq{Columns: cols, Rows: [][]any{{1.0, 10.0, "jun.xlsx", 2.0, "60", nil}}})
	if err != nil || len(out.Before.Rows) != 0 || len(out.After.Rows) != 1 || out.Result.Added != 1 {
		t.Fatalf("planilha nova: %+v %v", out, err)
	}
	if _, err := os.Stat(path); !os.IsNotExist(err) {
		t.Fatalf("a conferência criou a planilha: %v", err)
	}

	if _, err := writePlanilha(path, gravarReq{Columns: cols, Rows: [][]any{{1.0, 10.0, "jun.xlsx", 2.0, nil, "conferido"}}}, false); err != nil {
		t.Fatal(err)
	}
	orig, _ := os.ReadFile(path)
	out, err = conferir(path, gravarReq{Columns: cols, Rows: [][]any{
		{1.0, 10.0, "jun.xlsx", 2.0, "60", nil}, // completa o Pitch
		{1.0, 20.0, "jun.xlsx", 3.0, "90", nil}, // novo
	}})
	if err != nil || out.Result.Added != 1 || out.Result.Completed != 1 {
		t.Fatalf("conferência: %+v %v", out.Result, err)
	}
	if now, _ := os.ReadFile(path); !bytes.Equal(now, orig) {
		t.Errorf("a conferência mudou a planilha")
	}
	if _, err := os.Stat(backupPath(path)); !os.IsNotExist(err) {
		t.Errorf("a conferência fez cópia .bak")
	}
	at := map[string]int{}
	for i, c := range out.After.Cols {
		at[c] = i
	}
	if len(out.Before.Rows) != 1 || out.Before.Rows[0][at["AT_MCP2_PIT_M"]] != nil || out.Before.Rows[0][at["Order Quantity"]] != 2.0 {
		t.Errorf("antes = %v", out.Before.Rows)
	}
	if len(out.After.Rows) != 2 || out.After.Rows[0][at["AT_MCP2_PIT_M"]] != "60" || out.After.Rows[1][at["Order Quantity"]] != 3.0 || out.After.Sheet != dataSheet {
		t.Errorf("depois = %v", out.After.Rows)
	}
}
