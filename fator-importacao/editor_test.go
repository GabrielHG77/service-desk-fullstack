package main

import (
	"os"
	"strings"
	"testing"
)

func TestEditarCelulaDaPlanilha(t *testing.T) {
	raiz, planilha := arvore(t)
	regras := RegrasPadrao()
	if _, err := Consolidar(OpcoesConsolidar{Raiz: raiz, Planilha: planilha, Meses: []string{"2026-08"}, Regras: regras}); err != nil {
		t.Fatal(err)
	}
	achaTotal := func(a *Aba, nref string) LinhaAba {
		for _, l := range a.Linhas {
			if l.NRef == nref && l.Total {
				return l
			}
		}
		t.Fatalf("linha de total de %s não encontrada", nref)
		return LinhaAba{}
	}

	antes, err := LerAba(planilha, "SEA", regras)
	if err != nil {
		t.Fatal(err)
	}
	tot := achaTotal(antes, "B26TESTE01")
	L := layouts["SEA"]
	totalAntes := numCru(tot.V[L.total-1])
	if totalAntes <= 0 {
		t.Fatalf("total calculado vazio: %q", tot.V[L.total-1])
	}

	// O que a analista digita em Outros entra no Total.
	e := EditaCelula{Modal: "SEA", Linha: tot.Linha, Col: L.outros, NRef: "B26TESTE01", Valor: "1.000,50"}
	if err := EditarCelula(planilha, e, regras); err != nil {
		t.Fatal(err)
	}
	depois, _ := LerAba(planilha, "SEA", regras)
	tot2 := achaTotal(depois, "B26TESTE01")
	if !perto(numCru(tot2.V[L.outros-1]), 1000.5) {
		t.Errorf("Outros gravado = %q, queria 1000.5", tot2.V[L.outros-1])
	}
	if !perto(numCru(tot2.V[L.total-1]), totalAntes+1000.5) {
		t.Errorf("total depois = %q, queria %v", tot2.V[L.total-1], totalAntes+1000.5)
	}
	if len(depois.Linhas) != len(antes.Linhas) {
		t.Errorf("editar não pode mudar o número de linhas: %d -> %d", len(antes.Linhas), len(depois.Linhas))
	}
	if _, err := os.Stat(strings.TrimSuffix(planilha, ".xlsx") + ".bak.xlsx"); err != nil {
		t.Errorf("faltou o backup antes de editar: %v", err)
	}

	recusas := map[string]EditaCelula{
		"coluna Total":        {Modal: "SEA", Linha: tot.Linha, Col: L.total, NRef: "B26TESTE01", Valor: "1"},
		"coluna N/Ref.":       {Modal: "SEA", Linha: tot.Linha, Col: 1, NRef: "B26TESTE01", Valor: "X"},
		"linha de outro":      {Modal: "SEA", Linha: tot.Linha, Col: L.outros, NRef: "OUTRO", Valor: "1"},
		"número inválido":     {Modal: "SEA", Linha: tot.Linha, Col: L.outros, NRef: "B26TESTE01", Valor: "abc"},
		"modal desconhecido":  {Modal: "XYZ", Linha: 2, Col: 3, NRef: "B26TESTE01", Valor: "1"},
		"coluna Modal":        {Modal: "SEA", Linha: tot.Linha, Col: 7, NRef: "B26TESTE01", Valor: "AIR"},
		"Mercadoria no total": {Modal: "SEA", Linha: tot.Linha, Col: 8, NRef: "B26TESTE01", Valor: "X"},
		"cabeçalho":           {Modal: "SEA", Linha: 1, Col: 3, NRef: "N/Ref.", Valor: "1"},
	}
	for nome, r := range recusas {
		if err := EditarCelula(planilha, r, regras); err == nil {
			t.Errorf("%s: devia recusar", nome)
		}
	}

	// Limpar a célula volta Outros para vazio.
	e.Valor = ""
	if err := EditarCelula(planilha, e, regras); err != nil {
		t.Fatal(err)
	}
	limpa, _ := LerAba(planilha, "SEA", regras)
	if v := achaTotal(limpa, "B26TESTE01").V[L.outros-1]; strings.TrimSpace(v) != "" {
		t.Errorf("Outros devia ficar vazio, veio %q", v)
	}
}
