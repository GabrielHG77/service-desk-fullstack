package main

import (
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestFormulaDeConta(t *testing.T) {
	ok := func(id string) bool { return identOk(id, nil) }
	n, err := compilarFormula("(cif + ii) * 0,5 - -2 / siscomex", ok)
	if err != nil {
		t.Fatal(err)
	}
	v := map[string]float64{"cif": 100, "ii": 20, "siscomex": 4}
	if got := n.avaliar(func(id string) float64 { return v[id] }); !perto(got, 60.5) { // 60 + 0,5
		t.Errorf("avaliar = %v", got)
	}
	if got := n.excel(func(id string) string { return "X" + id }); got != "(((Xcif+Xii)*0.5)-((-2)/Xsiscomex))" {
		t.Errorf("excel = %s", got)
	}
	// Divisão por zero vira 0, como o IFERROR da planilha.
	z, _ := compilarFormula("cif/ii", ok)
	if got := z.avaliar(func(string) float64 { return 0 }); got != 0 {
		t.Errorf("cif/0 = %v", got)
	}
	for _, ruim := range []string{"", "cif+", "(cif", "foo*2", "cif $ 2", "total+1"} {
		if _, err := compilarFormula(ruim, ok); err == nil {
			t.Errorf("aceitou %q", ruim)
		}
	}
}

func TestExtrasDoTexto(t *testing.T) {
	contas := []Conta{
		{Chave: "c1", Origem: "palavra", Palavra: "taxa de lacre"},
		{Chave: "c2", Origem: "palavra", Palavra: "Scanner", Somar: true},
	}
	texto := "Taxa de Lacre ..... 10,50\nScanner 5,00\nScanner 2,25\nTaxa de lacre 99,00"
	got := ExtrasDoTexto(texto, contas)
	if !perto(got["c1"], 10.5) || !perto(got["c2"], 7.25) {
		t.Errorf("extras = %v", got)
	}
}

func TestContasPontaAPonta(t *testing.T) {
	raiz, planilha := arvore(t)
	regras := RegrasPadrao()
	regras.Contas = normalizarContas([]Conta{
		{Rotulo: "Imposto extra", Origem: "calculo", Formula: "cif*0,1", NoTotal: true},
		{Rotulo: "Taxa manual", Origem: "manual", NoTotal: true},
		{Rotulo: "Dobro", Origem: "calculo", Formula: "c1*2", NoTotal: false},
		{Rotulo: "Inválida", Origem: "calculo", Formula: "c9*2"},
	})
	if len(regras.Contas) != 3 {
		t.Fatalf("a conta inválida devia cair: %+v", regras.Contas)
	}
	if _, err := Consolidar(OpcoesConsolidar{Raiz: raiz, Planilha: planilha, Meses: []string{"2026-08"}, Regras: regras}); err != nil {
		t.Fatal(err)
	}
	aba, err := LerAba(planilha, "SEA", regras)
	if err != nil {
		t.Fatal(err)
	}
	L := layouts["SEA"]
	if got := aba.Cabecalho[L.pct]; got != "Imposto extra" {
		t.Fatalf("cabeçalho da conta: %q", got)
	}
	var tot LinhaAba
	for _, l := range aba.Linhas {
		if l.Total && l.NRef == "B26TESTE01" {
			tot = l
		}
	}
	cif := numCru(tot.V[10])
	c1 := numCru(tot.V[L.pct]) // primeira conta
	if !perto(c1, cif*0.1) || !perto(numCru(tot.V[L.pct+2]), cif*0.2) {
		t.Errorf("fórmulas: cif=%v c1=%v dobro=%v", cif, c1, tot.V[L.pct+2])
	}
	base := 0.0
	for _, c := range RegrasPadrao().ColunasFixas("SEA") {
		base += numCru(tot.V[c-1])
	}
	if !perto(numCru(tot.V[L.total-1]), base+c1) {
		t.Errorf("total = %v, esperado %v", tot.V[L.total-1], base+c1)
	}

	// A coluna manual aceita digitação e entra no Total; a de fórmula não.
	e := EditaCelula{Modal: "SEA", Linha: tot.Linha, Col: L.pct + 2, NRef: "B26TESTE01", Valor: "50,00"}
	if err := EditarCelula(planilha, e, regras); err != nil {
		t.Fatal(err)
	}
	e.Col = L.pct + 1
	if err := EditarCelula(planilha, e, regras); err == nil {
		t.Errorf("editou conta de fórmula")
	}
	aba, _ = LerAba(planilha, "SEA", regras)
	for _, l := range aba.Linhas {
		if l.Total && l.NRef == "B26TESTE01" && !perto(numCru(l.V[L.total-1]), base+c1+50) {
			t.Errorf("total depois da digitação = %v", l.V[L.total-1])
		}
	}

	// Remover a conta esvazia a coluna na planilha.
	antes := regras.Contas
	regras.Contas = regras.Contas[:1]
	if err := aplicarContas(planilha, regras, antes[1:]); err != nil {
		t.Fatal(err)
	}
	aba, _ = LerAba(planilha, "SEA", regras)
	for _, l := range aba.Linhas {
		if l.Total && l.NRef == "B26TESTE01" {
			if len(l.V) > L.pct+1 && numCru(l.V[L.pct+1]) != 0 {
				t.Errorf("coluna removida ainda tem valor: %q", l.V[L.pct+1])
			}
		}
	}
	c, _ := LerConsolidado(planilha, regras)
	if len(c.Pedidos) == 0 || c.Pedidos[0].Comp["c1"] == 0 {
		t.Errorf("gráficos não enxergam a conta: %+v", c.Pedidos)
	}
}

func TestContaPercentual(t *testing.T) {
	raiz, planilha := arvore(t)
	regras := RegrasPadrao()
	regras.Contas = normalizarContas([]Conta{
		{Rotulo: "II sobre CIF", Origem: "calculo", Formula: "ii/cif", Formato: "percentual", NoTotal: true},
	})
	if regras.Contas[0].NoTotal {
		t.Fatalf("percentual não pode entrar no Total: %+v", regras.Contas[0])
	}
	if _, err := Consolidar(OpcoesConsolidar{Raiz: raiz, Planilha: planilha, Meses: []string{"2026-08"}, Regras: regras}); err != nil {
		t.Fatal(err)
	}
	aba, err := LerAba(planilha, "SEA", regras)
	if err != nil {
		t.Fatal(err)
	}
	col := layouts["SEA"].pct + 1
	if len(aba.Percentuais) != 2 || aba.Percentuais[1] != col {
		t.Fatalf("percentuais = %v", aba.Percentuais)
	}
	for _, l := range aba.Linhas {
		if l.Total && l.NRef == "B26TESTE01" {
			if !perto(numCru(l.V[col-1]), numCru(l.V[11])/numCru(l.V[10])) {
				t.Errorf("fração = %q", l.V[col-1])
			}
		}
	}
	c, _ := LerConsolidado(planilha, regras)
	if _, ok := c.Pedidos[0].Comp["c1"]; ok {
		t.Errorf("percentual entrou na composição em R$")
	}
}

func TestAlterarLinhas(t *testing.T) {
	raiz, planilha := arvore(t)
	regras := RegrasPadrao()
	if _, err := Consolidar(OpcoesConsolidar{Raiz: raiz, Planilha: planilha, Meses: []string{"2026-08"}, Regras: regras}); err != nil {
		t.Fatal(err)
	}
	L := layouts["SEA"]
	ler := func() *Aba {
		a, err := LerAba(planilha, "SEA", regras)
		if err != nil {
			t.Fatal(err)
		}
		return a
	}
	total := func(a *Aba, nref string) (LinhaAba, int) {
		itens := 0
		var tot LinhaAba
		for _, l := range a.Linhas {
			if l.NRef == nref && l.Total {
				tot = l
			} else if l.NRef == nref {
				itens++
			}
		}
		return tot, itens
	}
	antes := ler()
	tot, itens := total(antes, "B26TESTE01")
	totalAntes := numCru(tot.V[L.total-1])

	// Item novo entra antes do total e não muda o Total do pedido.
	if err := AlterarLinhas(planilha, AlteraLinhas{Modal: "SEA", Op: "novo-item", Linha: tot.Linha, NRef: "B26TESTE01"}, regras); err != nil {
		t.Fatal(err)
	}
	a := ler()
	tot2, itens2 := total(a, "B26TESTE01")
	if itens2 != itens+1 || tot2.Linha != tot.Linha+1 || !perto(numCru(tot2.V[L.total-1]), totalAntes) {
		t.Fatalf("novo item: itens %d→%d, linha %d→%d, total %v→%v", itens, itens2, tot.Linha, tot2.Linha, totalAntes, tot2.V[L.total-1])
	}
	f, err := excelize.OpenFile(planilha)
	if err != nil {
		t.Fatal(err)
	}
	if got, _ := f.GetCellFormula("SEA", cel(L.total, tot2.Linha)); got != regras.FormulaTotal("SEA", tot2.Linha) {
		t.Errorf("fórmula do total depois de inserir: %q", got)
	}
	f.Close()
	// Excluir a linha do item novo volta ao que era; a linha de total não se exclui sozinha.
	if err := AlterarLinhas(planilha, AlteraLinhas{Modal: "SEA", Op: "excluir-linha", Linha: tot2.Linha, NRef: "B26TESTE01"}, regras); err == nil {
		t.Errorf("excluiu a linha de total")
	}
	if err := AlterarLinhas(planilha, AlteraLinhas{Modal: "SEA", Op: "excluir-linha", Linha: tot.Linha, NRef: "B26TESTE01"}, regras); err != nil {
		t.Fatal(err)
	}
	a = ler()
	if tot3, itens3 := total(a, "B26TESTE01"); itens3 != itens || !perto(numCru(tot3.V[L.total-1]), totalAntes) {
		t.Fatalf("depois de excluir: itens %d, total %v", itens3, tot3.V[L.total-1])
	}
	// Pedido novo à mão: duplicado é recusado; depois digitar CIF e Outros entra na conta.
	nv := AlteraLinhas{Modal: "SEA", Op: "novo-pedido", NRef: "MANUAL01"}
	if err := AlterarLinhas(planilha, nv, regras); err != nil {
		t.Fatal(err)
	}
	if err := AlterarLinhas(planilha, nv, regras); err == nil {
		t.Errorf("aceitou N/Ref. repetida")
	}
	a = ler()
	tm, _ := total(a, "MANUAL01")
	if tm.Linha == 0 {
		t.Fatalf("pedido manual sem linha de total")
	}
	if err := EditarCelula(planilha, EditaCelula{Modal: "SEA", Linha: tm.Linha, Col: L.outros, NRef: "MANUAL01", Valor: "10,00"}, regras); err != nil {
		t.Fatal(err)
	}
	// Excluir o pedido inteiro; o outro pedido continua com o mesmo total (as fórmulas acompanharam as linhas).
	if err := AlterarLinhas(planilha, AlteraLinhas{Modal: "SEA", Op: "excluir-pedido", NRef: "MANUAL01"}, regras); err != nil {
		t.Fatal(err)
	}
	a = ler()
	if tm, _ := total(a, "MANUAL01"); tm.Linha != 0 {
		t.Errorf("pedido não foi excluído")
	}
	if tot4, _ := total(a, "B26TESTE01"); !perto(numCru(tot4.V[L.total-1]), totalAntes) {
		t.Errorf("total do pedido mudou: %v", tot4.V[L.total-1])
	}
}
