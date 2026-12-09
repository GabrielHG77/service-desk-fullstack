package main

import (
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strings"
)

type Alvo struct {
	Mes   string `json:"mes"`
	Modal string `json:"modal"`
	NRef  string `json:"nref"`
	Dir   string `json:"dir"`
}

type Somas struct {
	Qtde     float64 `json:"qtde"`
	CIF      float64 `json:"cif"`
	II       float64 `json:"ii"`
	Siscomex float64 `json:"siscomex"`
}

type Pedido struct {
	Alvo
	Itens          []Item       `json:"-"`
	NumItens       int          `json:"itens"`
	Custos         Custos       `json:"custos"`
	Somas          Somas        `json:"somas"`
	Total          float64      `json:"total"`
	CIF            float64      `json:"cif"`
	Fator          float64      `json:"fator"`
	FatorLogistico float64      `json:"fatorLogistico"`
	Exportador     string       `json:"exportador"`
	PDFs           ResultadoPDF `json:"pdfs"`
	Pendencias     []string     `json:"pendencias,omitempty"`
}

type Erro struct {
	Pasta  string `json:"pasta"`
	Mes    string `json:"mes"`
	Modal  string `json:"modal"`
	NRef   string `json:"nref"`
	Motivo string `json:"motivo"`
}

type Agregado struct {
	Pedidos        int     `json:"pedidos"`
	Linhas         int     `json:"linhas"`
	CIF            float64 `json:"cif"`
	Total          float64 `json:"total"`
	FatorPonderado float64 `json:"fatorPonderado"`
	FatorLogistico float64 `json:"fatorLogistico"`
}

type Resultado struct {
	DryRun      bool                `json:"dryRun"`
	Gravado     bool                `json:"gravado"`
	Adicionados []*Pedido           `json:"adicionados"`
	Pulados     []string            `json:"pulados"`
	Erros       []Erro              `json:"erros"`
	Avisos      []*Pedido           `json:"avisos"`
	Totais      map[string]Agregado `json:"totais"`
}

func subpastas(dir string) []string {
	entradas, err := os.ReadDir(dir)
	if err != nil {
		return nil // pasta ausente não é erro aqui: a tela já avisa sobre a raiz
	}
	var nomes []string
	for _, e := range entradas {
		if e.IsDir() {
			nomes = append(nomes, e.Name())
		}
	}
	sort.Strings(nomes)
	return nomes
}

// Varrer percorre dados\<mês>\<modal>\<pedido>\ — modal em qualquer caixa.
func Varrer(raiz string) []Alvo {
	base := filepath.Join(raiz, "dados")
	var alvos []Alvo
	for _, mes := range subpastas(base) {
		for _, dirModal := range subpastas(filepath.Join(base, mes)) {
			modal := strings.ToUpper(dirModal)
			if modal != "AIR" && modal != "SEA" {
				continue
			}
			for _, nome := range subpastas(filepath.Join(base, mes, dirModal)) {
				dir := filepath.Join(base, mes, dirModal, nome)
				alvos = append(alvos, Alvo{mes, modal, nrefDaPasta(dir, nome), dir})
			}
		}
	}
	return alvos
}

// A N/Ref. é o nome do arquivo de materiais, não o da pasta. Sem resolver isso
// aqui, a contagem de "já na planilha" compara a chave errada e todo pedido já
// consolidado volta a aparecer como novo.
func nrefDaPasta(dir, nomeDaPasta string) string {
	arq, _, err := arquivoDeMateriais(dir)
	if err != nil {
		return nomeDaPasta // pasta sem materiais: grava com o nome da pasta
	}
	return NRefDe(arq)
}

// Nome no padrão da N/Ref. (B2600051492): desempata quando a pasta tem mais de uma planilha.
var padraoNRef = regexp.MustCompile(`^[A-Za-z]{1,3}\d{6,}$`)

// arquivoDeMateriais escolhe um arquivo e devolve os que ficaram de fora. Mais de um candidato não é erro:
// vence o que tem nome de N/Ref.; empate fica com o primeiro em ordem alfabética.
func arquivoDeMateriais(dir string) (string, []string, error) {
	entradas, err := os.ReadDir(dir)
	if err != nil {
		return "", nil, err
	}
	var cand []string
	for _, e := range entradas {
		n := e.Name()
		ext := strings.ToLower(filepath.Ext(n))
		// ~$ é o arquivo de bloqueio que o Excel deixa com a planilha aberta.
		if !e.IsDir() && (ext == ".xlsx" || ext == ".csv") && !strings.HasPrefix(n, "~$") {
			cand = append(cand, n)
		}
	}
	if len(cand) == 0 {
		return "", nil, fmt.Errorf("nenhum arquivo de materiais (.xlsx/.csv) na pasta")
	}
	sort.SliceStable(cand, func(i, j int) bool {
		pi, pj := padraoNRef.MatchString(NRefDe(cand[i])), padraoNRef.MatchString(NRefDe(cand[j]))
		if pi != pj {
			return pi
		}
		return cand[i] < cand[j]
	})
	return filepath.Join(dir, cand[0]), cand[1:], nil
}

// ProcessarPedido lê o que der. Falta de materiais ou arquivo fora do padrão vira pendência, não erro:
// o pedido é gravado com o que existe e a analista completa o resto na aba Planilha.
func ProcessarPedido(a Alvo, r Regras) (*Pedido, error) {
	pdfs, err := CustosDoPedido(a.Dir, r.Contas)
	if err != nil {
		return nil, err // pasta ilegível: não há o que gravar
	}
	var pend []string
	nref := a.NRef
	var itens []Item
	arq, ignorados, err := arquivoDeMateriais(a.Dir)
	if err != nil {
		pend = append(pend, err.Error())
	} else {
		if len(ignorados) > 0 {
			pend = append(pend, fmt.Sprintf("usei %s; ignorei %s", filepath.Base(arq), strings.Join(ignorados, ", ")))
		}
		nref = NRefDe(arq) // o nome do arquivo manda, não o da pasta
		if _, lidos, err := LerMateriais(arq); err != nil {
			pend = append(pend, fmt.Sprintf("não consegui ler %s: %v", filepath.Base(arq), err))
		} else if len(lidos) == 0 {
			pend = append(pend, fmt.Sprintf("%s não tem linhas com Descricao", filepath.Base(arq)))
		} else {
			itens = lidos
		}
	}
	if len(itens) == 0 {
		// Uma linha vazia para a analista preencher: sem ela o pedido não teria onde receber os materiais.
		itens = []Item{{Descricao: "(preencher materiais)"}}
	}

	var s Somas
	exportador := ""
	for _, it := range itens {
		s.Qtde += it.Qtde
		s.CIF += it.CIF
		s.II += it.II
		s.Siscomex += it.Siscomex
		if exportador == "" {
			exportador = it.Exportador
		}
	}
	if s.CIF <= 0 && len(pend) == 0 {
		pend = append(pend, "CIF Total somado é zero — confira os valores do arquivo de materiais")
	}

	// Só os componentes escolhidos nas regras. PIS/COFINS/ICMS nunca entram:
	// são recuperáveis e nem chegam a ser lidos do arquivo de materiais.
	total := r.Total(s, pdfs.Custos) + r.TotalExtras(a.Modal, s, pdfs.Custos)
	logistico := total - r.Imposto(s)

	p := &Pedido{
		Alvo: a, Itens: itens, NumItens: len(itens),
		Custos: pdfs.Custos, Somas: s, Total: total, CIF: s.CIF,
		Exportador: exportador, PDFs: pdfs, Pendencias: pend,
	}
	if s.CIF > 0 { // sem CIF o fator não existe; dividir daria Inf, que o JSON não aceita
		p.Fator, p.FatorLogistico = total/s.CIF, logistico/s.CIF
	}
	p.NRef = nref
	return p, nil
}

type OpcoesConsolidar struct {
	Raiz, Planilha string
	Meses          []string
	DryRun         bool
	Reprocessar    bool
	Regras         Regras
}

func Consolidar(o OpcoesConsolidar) (*Resultado, error) {
	regras := o.Regras.Normalizar()
	alvo := map[string]bool{}
	for _, m := range o.Meses {
		alvo[m] = true
	}
	var candidatos []Alvo
	for _, a := range Varrer(o.Raiz) {
		if alvo[a.Mes] {
			candidatos = append(candidatos, a)
		}
	}

	pl, err := AbrirPlanilha(o.Planilha)
	if err != nil {
		return nil, err
	}
	defer pl.Close()
	if len(regras.Contas) > 0 {
		if err := pl.GarantirContas(regras, nil); err != nil {
			return nil, err
		}
	}

	existentes := map[string]map[string]bool{
		"AIR": pl.NRefsExistentes("AIR"),
		"SEA": pl.NRefsExistentes("SEA"),
	}
	if o.Reprocessar {
		for _, modal := range []string{"AIR", "SEA"} {
			nrefs := map[string]bool{}
			for _, a := range candidatos {
				if a.Modal == modal {
					nrefs[a.NRef] = true
				}
			}
			pl.RemoverNRefs(modal, nrefs)
			existentes[modal] = pl.NRefsExistentes(modal)
		}
	}

	r := &Resultado{
		DryRun: o.DryRun, Adicionados: []*Pedido{}, Pulados: []string{},
		Erros: []Erro{}, Avisos: []*Pedido{},
	}
	for _, a := range candidatos {
		if existentes[a.Modal][a.NRef] {
			r.Pulados = append(r.Pulados, a.NRef)
			continue
		}
		p, err := ProcessarPedido(a, regras)
		if err != nil {
			// Pasta que falha não derruba a execução: registra e segue.
			r.Erros = append(r.Erros, Erro{a.Dir, a.Mes, a.Modal, a.NRef, err.Error()})
			continue
		}
		if existentes[a.Modal][p.NRef] {
			r.Pulados = append(r.Pulados, p.NRef)
			continue
		}
		if err := pl.GravarPedido(p, regras); err != nil {
			r.Erros = append(r.Erros, Erro{a.Dir, a.Mes, a.Modal, p.NRef, err.Error()})
			continue
		}
		existentes[a.Modal][p.NRef] = true
		r.Adicionados = append(r.Adicionados, p)
		if p.CIF > 0 && (p.Fator < regras.Faixa.Min || p.Fator > regras.Faixa.Max) {
			r.Avisos = append(r.Avisos, p)
		}
	}

	precisaGravar := len(r.Adicionados) > 0 || o.Reprocessar
	if !o.DryRun && precisaGravar {
		if err := pl.SalvarPlanilha(o.Planilha); err != nil {
			return nil, err
		}
		r.Gravado = true
	}
	r.Totais = agregar(r.Adicionados, regras)
	return r, nil
}

// Fator ponderado: soma dos custos / soma dos CIF. A média simples dá o mesmo
// peso a um pedido de R$ 4,5 mil e a um de R$ 925 mil, e engana.
func agregar(pedidos []*Pedido, regras Regras) map[string]Agregado {
	out := map[string]Agregado{}
	for _, modal := range []string{"AIR", "SEA"} {
		var ag Agregado
		var imposto float64
		for _, p := range pedidos {
			if p.Modal != modal || p.CIF <= 0 { // sem CIF o custo do pedido inflaria o fator do grupo
				continue
			}
			ag.Pedidos++
			ag.Linhas += p.NumItens
			ag.CIF += p.Somas.CIF
			ag.Total += p.Total
			imposto += regras.Imposto(p.Somas)
		}
		if ag.CIF > 0 {
			ag.FatorPonderado = ag.Total / ag.CIF
			ag.FatorLogistico = (ag.Total - imposto) / ag.CIF
		}
		out[modal] = ag
	}
	return out
}
