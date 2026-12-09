package main

import (
	"fmt"
	"io"
	"os"
	"sort"
	"strings"

	"github.com/xuri/excelize/v2"
)

// Linha de material: Mercadoria preenchida, Modal vazio.
// Linha de total:    o contrário. É o que separa os dois níveis depois.
var cabecalhos = map[string][]string{
	"SEA": {"N/Ref.", "Data", "Nr.DI/Duimp", "Ref. Cliente", "Origem", "Exportador", "Modal",
		"Mercadoria", "Qtde", "Unidade de Medida", "Valor BRL", "II (R$)", "Tx. Siscomex (R$)",
		"Valor Frete Rodoviário", "MARINHA MERCANTE", "Despesas na Origem", "Armazenagem (R$)",
		"Honorarios (R$)", "Frete Maritímo (R$)", "Outros (R$)", "Total (R$)", "Percentual Custo de Importação"},
	// Aéreo não tem Marinha Mercante: tudo dali para a direita anda uma coluna.
	"AIR": {"N/Ref.", "Data", "Nr.DI/Duimp", "Ref. Cliente", "Origem", "Exportador", "Modal",
		"Mercadoria", "Qtde", "Unidade de Medida", "Valor BRL", "II (R$)", "Tx. Siscomex (R$)",
		"Valor Frete Rodoviário", "Despesas na Origem", "Armazenagem (R$)",
		"Honorarios (R$)", "Frete Aéreo (R$)", "Outros (R$)", "Total (R$)", "Percentual Custo de Importação"},
}

// Índice 1-based das colunas que mudam entre os modais. marinha 0 = não existe.
type layout struct {
	rodoviario, marinha, origem, armazenagem, honorarios, freteIntl, outros, total, pct int
}

var layouts = map[string]layout{
	"SEA": {rodoviario: 14, marinha: 15, origem: 16, armazenagem: 17, honorarios: 18, freteIntl: 19, outros: 20, total: 21, pct: 22},
	"AIR": {rodoviario: 14, marinha: 0, origem: 15, armazenagem: 16, honorarios: 17, freteIntl: 18, outros: 19, total: 20, pct: 21},
}

type Planilha struct {
	f                     *excelize.File
	estMoeda, estPct      int
	estData, estCabecalho int
	proxima               map[string]int // próxima linha livre por aba
}

func ptr(s string) *string { return &s }

func AbrirPlanilha(caminho string) (*Planilha, error) {
	var f *excelize.File
	st, err := os.Stat(caminho)
	switch {
	case err == nil && st.Size() > 0:
		if f, err = excelize.OpenFile(caminho); err != nil {
			return nil, err
		}
	case err != nil && !os.IsNotExist(err):
		return nil, err
	default:
		// Inclui a planilha de 0 bytes, que estoura com erro críptico se aberta.
		f = excelize.NewFile()
	}

	p := &Planilha{f: f, proxima: map[string]int{}}
	estilos := []struct {
		destino *int
		estilo  *excelize.Style
	}{
		{&p.estMoeda, &excelize.Style{CustomNumFmt: ptr("#,##0.00")}},
		{&p.estPct, &excelize.Style{CustomNumFmt: ptr("0.0%")}},
		// Formato de data explícito: a máquina está em inglês e não decide isso.
		{&p.estData, &excelize.Style{CustomNumFmt: ptr("dd/mm/yyyy")}},
		{&p.estCabecalho, &excelize.Style{Font: &excelize.Font{Bold: true}}},
	}
	for _, e := range estilos {
		id, err := f.NewStyle(e.estilo)
		if err != nil {
			return nil, err
		}
		*e.destino = id
	}

	for _, modal := range []string{"AIR", "SEA"} {
		i, err := f.GetSheetIndex(modal)
		if err != nil {
			return nil, err
		}
		if i == -1 {
			if _, err := f.NewSheet(modal); err != nil {
				return nil, err
			}
		}
		linhas, err := f.GetRows(modal)
		if err != nil {
			return nil, err
		}
		if len(linhas) == 0 || len(linhas[0]) == 0 || strings.TrimSpace(linhas[0][0]) == "" {
			cab := cabecalhos[modal]
			if err := f.SetSheetRow(modal, "A1", &cab); err != nil {
				return nil, err
			}
			fim, _ := excelize.ColumnNumberToName(len(cab))
			f.SetCellStyle(modal, "A1", fim+"1", p.estCabecalho)
			p.proxima[modal] = 2
		} else {
			p.proxima[modal] = len(linhas) + 1
		}
	}
	// Aba padrão do arquivo novo, que não faz parte do layout.
	if i, _ := f.GetSheetIndex("Sheet1"); i != -1 {
		f.DeleteSheet("Sheet1")
	}
	if i, _ := f.GetSheetIndex("AIR"); i != -1 {
		f.SetActiveSheet(i)
	}
	return p, nil
}

func cel(col, linha int) string {
	nome, _ := excelize.CoordinatesToCellName(col, linha)
	return nome
}

func colNome(i int) string {
	n, _ := excelize.ColumnNumberToName(i)
	return n
}

// NRefsExistentes lê a coluna A: a N/Ref. é a chave que bloqueia regravação.
func (p *Planilha) NRefsExistentes(modal string) map[string]bool {
	set := map[string]bool{}
	linhas, err := p.f.GetRows(modal)
	if err != nil {
		return set
	}
	for i, l := range linhas {
		if i == 0 || len(l) == 0 {
			continue
		}
		if v := strings.TrimSpace(l[0]); v != "" {
			set[v] = true
		}
	}
	return set
}

// RemoverNRefs apaga as linhas daqueles pedidos. Usado só pelo reprocessamento
// explícito, nunca como efeito colateral de marcar o mês.
func (p *Planilha) RemoverNRefs(modal string, nrefs map[string]bool) int {
	linhas, err := p.f.GetRows(modal)
	if err != nil {
		return 0
	}
	var alvo []int
	for i, l := range linhas {
		if i == 0 || len(l) == 0 {
			continue
		}
		if nrefs[strings.TrimSpace(l[0])] {
			alvo = append(alvo, i+1)
		}
	}
	sort.Sort(sort.Reverse(sort.IntSlice(alvo)))
	for _, n := range alvo {
		p.f.RemoveRow(modal, n)
	}
	if novas, err := p.f.GetRows(modal); err == nil {
		p.proxima[modal] = len(novas) + 1
	}
	return len(alvo)
}

func (p *Planilha) moeda(modal string, col, linha int, v float64) {
	c := cel(col, linha)
	p.f.SetCellFloat(modal, c, v, 2, 64)
	p.f.SetCellStyle(modal, c, c, p.estMoeda)
}

func (p *Planilha) GravarPedido(ped *Pedido, regras Regras) error {
	modal := ped.Modal
	L := layouts[modal]

	for _, it := range ped.Itens {
		n := p.proxima[modal]
		p.proxima[modal]++
		p.f.SetCellStr(modal, cel(1, n), ped.NRef)
		if it.TemData {
			c := cel(2, n)
			if err := p.f.SetCellValue(modal, c, it.Data); err != nil {
				return err
			}
			p.f.SetCellStyle(modal, c, c, p.estData)
		}
		p.f.SetCellStr(modal, cel(3, n), it.DI)
		p.f.SetCellStr(modal, cel(4, n), it.Pedido)
		p.f.SetCellStr(modal, cel(8, n), it.Descricao)
		p.f.SetCellFloat(modal, cel(9, n), it.Qtde, -1, 64)
		p.f.SetCellStr(modal, cel(10, n), it.Unidade)
		p.moeda(modal, 11, n, it.CIF)
		p.moeda(modal, 12, n, it.II)
		p.moeda(modal, 13, n, it.Siscomex)
	}

	n := p.proxima[modal]
	p.proxima[modal]++
	p.f.SetCellStr(modal, cel(1, n), ped.NRef)
	if len(ped.Itens) > 0 {
		p.f.SetCellStr(modal, cel(4, n), ped.Itens[0].Pedido)
	}
	p.f.SetCellStr(modal, cel(6, n), ped.Exportador)
	p.f.SetCellStr(modal, cel(7, n), modal)
	p.f.SetCellFloat(modal, cel(9, n), ped.Somas.Qtde, -1, 64)
	p.moeda(modal, 11, n, ped.Somas.CIF)
	p.moeda(modal, 12, n, ped.Somas.II)
	p.moeda(modal, 13, n, ped.Somas.Siscomex)
	p.moeda(modal, L.rodoviario, n, ped.Custos.Rodoviario)
	if L.marinha > 0 {
		p.moeda(modal, L.marinha, n, ped.Custos.Marinha)
	}
	p.moeda(modal, L.origem, n, ped.Custos.Origem)
	p.moeda(modal, L.armazenagem, n, ped.Custos.Armazenagem)
	p.moeda(modal, L.honorarios, n, ped.Custos.Honorarios)
	p.moeda(modal, L.freteIntl, n, ped.Custos.FreteIntl)

	// Outros fica vazia de propósito: a analista digita ali à mão. Zero obrigaria
	// a apagar antes. Como Total é fórmula até Outros, o que ela digitar entra.
	cTotal := cel(L.total, n)
	if err := p.f.SetCellFormula(modal, cTotal, regras.FormulaTotal(modal, n)); err != nil {
		return err
	}
	p.f.SetCellStyle(modal, cTotal, cTotal, p.estMoeda)

	cPct := cel(L.pct, n)
	if err := p.f.SetCellFormula(modal, cPct,
		fmt.Sprintf(`IF(%s%d=0,"",%s%d/%s%d)`, colNome(11), n, colNome(L.total), n, colNome(11), n)); err != nil {
		return err
	}
	p.f.SetCellStyle(modal, cPct, cPct, p.estPct)

	// Contas extras: palavra grava o valor achado na nota, cálculo grava a fórmula, manual fica vazia.
	for _, c := range regras.Contas {
		col := ColunaConta(modal, c)
		switch c.Origem {
		case "palavra":
			p.moeda(modal, col, n, ped.Custos.Extras[c.Chave])
		case "calculo":
			if err := p.f.SetCellFormula(modal, cel(col, n), regras.FormulaConta(modal, c, n)); err != nil {
				return err
			}
			p.f.SetCellStyle(modal, cel(col, n), cel(col, n), p.estiloConta(c))
		}
	}
	return nil
}

func (p *Planilha) estiloConta(c Conta) int {
	if c.Formato == "percentual" {
		return p.estPct
	}
	return p.estMoeda
}

// GarantirContas põe a planilha de acordo com as contas extras: cabeçalho de cada uma, fórmula das contas de cálculo
// e do Total nas linhas de total que já existem, e esvazia a coluna das contas removidas.
func (p *Planilha) GarantirContas(regras Regras, removidas []Conta) error {
	for _, modal := range []string{"AIR", "SEA"} {
		linhas, err := p.f.GetRows(modal)
		if err != nil {
			return err
		}
		L := layouts[modal]
		for _, c := range removidas {
			col := ColunaConta(modal, c)
			for i := range linhas {
				p.f.SetCellValue(modal, cel(col, i+1), nil)
			}
		}
		for _, c := range regras.Contas {
			col := ColunaConta(modal, c)
			p.f.SetCellStr(modal, cel(col, 1), c.Rotulo)
			p.f.SetCellStyle(modal, cel(col, 1), cel(col, 1), p.estCabecalho)
		}
		for i, l := range linhas {
			n := i + 1
			if i == 0 || strings.TrimSpace(celDa(l, 1)) == "" || strings.TrimSpace(celDa(l, 7)) == "" || strings.TrimSpace(celDa(l, 8)) != "" {
				continue // só linha de total
			}
			for _, c := range regras.Contas {
				if c.Origem != "calculo" {
					continue
				}
				col := ColunaConta(modal, c)
				if err := p.f.SetCellFormula(modal, cel(col, n), regras.FormulaConta(modal, c, n)); err != nil {
					return err
				}
				p.f.SetCellStyle(modal, cel(col, n), cel(col, n), p.estiloConta(c))
			}
			if err := p.f.SetCellFormula(modal, cel(L.total, n), regras.FormulaTotal(modal, n)); err != nil {
				return err
			}
			if err := p.f.SetCellFormula(modal, cel(L.pct, n),
				fmt.Sprintf(`IF(%s%d=0,"",%s%d/%s%d)`, colNome(11), n, colNome(L.total), n, colNome(11), n)); err != nil {
				return err
			}
		}
	}
	return nil
}

// SalvarPlanilha copia a planilha para .bak.xlsx antes de sobrescrever: o fluxo
// anterior escrevia direto e, se algo saísse errado no meio, não tinha volta.
func (p *Planilha) SalvarPlanilha(caminho string) error {
	if st, err := os.Stat(caminho); err == nil && st.Size() > 0 {
		if err := copiar(caminho, strings.TrimSuffix(caminho, ".xlsx")+".bak.xlsx"); err != nil {
			return err
		}
	} else if err != nil && !os.IsNotExist(err) {
		return err
	}
	return p.f.SaveAs(caminho)
}

func copiar(de, para string) error {
	o, err := os.Open(de)
	if err != nil {
		return err
	}
	defer o.Close()
	d, err := os.Create(para)
	if err != nil {
		return err
	}
	defer d.Close()
	if _, err = io.Copy(d, o); err != nil {
		return err
	}
	return d.Sync()
}

func (p *Planilha) Close() { p.f.Close() }

type PedidoGravado struct {
	NRef           string  `json:"nref"`
	Modal          string  `json:"modal"`
	Mes            string  `json:"mes"`
	Pasta          string  `json:"pasta,omitempty"` // mês da pasta em dados\ (ex.: Novembro); a data da DI pode cair em outro mês
	Exportador     string  `json:"exportador"`
	CIF            float64 `json:"cif"`
	Total          float64 `json:"total"`
	Imposto        float64 `json:"imposto"`
	Outros         float64 `json:"outros"`
	Fator          float64 `json:"fator"`
	FatorLogistico float64 `json:"fatorLogistico"`
	Linhas         int     `json:"linhas"`
	// Valor de cada componente do custo (mais "outros"), para mostrar de onde vem o total.
	Comp map[string]float64 `json:"comp"`
}

type Consolidado struct {
	Pedidos []PedidoGravado `json:"pedidos"`
	Aviso   string          `json:"aviso,omitempty"`
}

// LerConsolidado devolve o que já está gravado na planilha, para os gráficos
// cobrirem o histórico inteiro e não só a última execução.
//
// O Total é recalculado a partir das colunas de custo em vez de lido da coluna
// Total: lá mora uma fórmula, e o valor só fica em cache depois que o Excel
// abre o arquivo. Somar as colunas dá o mesmo número e funciona sempre.
func LerConsolidado(caminho string, regras Regras) (*Consolidado, error) {
	out := &Consolidado{Pedidos: []PedidoGravado{}}
	st, err := os.Stat(caminho)
	if err != nil {
		if os.IsNotExist(err) {
			out.Aviso = "a planilha ainda não existe"
			return out, nil
		}
		return nil, err
	}
	if st.Size() == 0 {
		out.Aviso = "a planilha está com 0 bytes"
		return out, nil
	}
	f, err := excelize.OpenFile(caminho)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	for _, modal := range []string{"AIR", "SEA"} {
		if i, _ := f.GetSheetIndex(modal); i == -1 {
			continue
		}
		linhas, err := f.GetRows(modal, excelize.Options{RawCellValue: true})
		if err != nil {
			return nil, err
		}
		L := layouts[modal]
		cols := regras.ColunasFixas(modal)
		meses, linhasPorNRef := map[string]string{}, map[string]int{}

		// Primeira passada: a linha de total não tem data, então o mês vem das
		// linhas de material do mesmo pedido.
		for i, l := range linhas {
			if i == 0 || len(l) < 8 {
				continue
			}
			nref := strings.TrimSpace(celDa(l, 1))
			if nref == "" || strings.TrimSpace(celDa(l, 8)) == "" {
				continue // não é linha de material
			}
			linhasPorNRef[nref]++
			if _, visto := meses[nref]; !visto {
				if d, ok := dataCrua(celDa(l, 2)); ok {
					meses[nref] = d.Format("2006-01")
				}
			}
		}

		for i, l := range linhas {
			if i == 0 {
				continue
			}
			nref := strings.TrimSpace(celDa(l, 1))
			// Linha de total: Modal preenchido e Mercadoria vazia.
			if nref == "" || strings.TrimSpace(celDa(l, 7)) == "" || strings.TrimSpace(celDa(l, 8)) != "" {
				continue
			}
			p := PedidoGravado{
				NRef: nref, Modal: modal, Mes: meses[nref],
				Exportador: strings.TrimSpace(celDa(l, 6)),
				CIF:        numCru(celDa(l, 11)),
				Outros:     numCru(celDa(l, L.outros)),
				Linhas:     linhasPorNRef[nref],
			}
			p.Comp = map[string]float64{
				"ii": numCru(celDa(l, 12)), "siscomex": numCru(celDa(l, 13)),
				"rodoviario": numCru(celDa(l, L.rodoviario)), "origem": numCru(celDa(l, L.origem)),
				"armazenagem": numCru(celDa(l, L.armazenagem)), "honorarios": numCru(celDa(l, L.honorarios)),
				"freteIntl": numCru(celDa(l, L.freteIntl)), "outros": p.Outros,
			}
			if L.marinha > 0 {
				p.Comp["marinha"] = numCru(celDa(l, L.marinha))
			}
			for _, c := range cols {
				p.Total += numCru(celDa(l, c))
			}
			vc := regras.ValoresContas(modal, func(c int) float64 { return numCru(celDa(l, c)) })
			for _, ct := range regras.Contas {
				if ct.Formato != "percentual" {
					p.Comp[ct.Chave] = vc[ct.Chave]
				}
				if ct.NoTotal {
					p.Total += vc[ct.Chave]
				}
			}
			if regras.Usa("ii") {
				p.Imposto += numCru(celDa(l, 12))
			}
			if regras.Usa("siscomex") {
				p.Imposto += numCru(celDa(l, 13))
			}
			if p.CIF > 0 {
				p.Fator = p.Total / p.CIF
				p.FatorLogistico = (p.Total - p.Imposto) / p.CIF
			}
			out.Pedidos = append(out.Pedidos, p)
		}
	}
	sort.Slice(out.Pedidos, func(a, b int) bool { return out.Pedidos[a].CIF > out.Pedidos[b].CIF })
	return out, nil
}

// celDa lê a coluna 1-based de uma linha que pode vir mais curta que o cabeçalho.
func celDa(linha []string, col int) string {
	if col > 0 && col <= len(linha) {
		return linha[col-1]
	}
	return ""
}
