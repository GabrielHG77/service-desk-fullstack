package main

import (
	"errors"
	"fmt"
	"math"
	"os"
	"regexp"
	"sort"
	"strconv"
	"strings"
)

// Conta é uma coluna extra, criada pela analista, à direita do Percentual. As colunas do layout (A–U/V) não mudam
// de lugar: o resto do app as lê por posição. O valor vem de uma de três origens:
//
//	manual  – digitado na aba Planilha;
//	palavra – o primeiro (ou a soma de todos os) valor depois da palavra nas notas em PDF;
//	calculo – fórmula entre outras colunas, por exemplo "cif*0,05" ou "ii+siscomex".
type Conta struct {
	Chave   string `json:"chave"`             // c1, c2…: estável, o que a fórmula e o histórico usam
	Rotulo  string `json:"rotulo"`            // cabeçalho da coluna
	Pos     int    `json:"pos"`               // 1 = primeira coluna depois do Percentual
	Origem  string `json:"origem"`            // manual | palavra | calculo
	Palavra string `json:"palavra,omitempty"` // origem palavra
	Somar   bool   `json:"somar,omitempty"`   // palavra: soma todas as ocorrências em vez da primeira
	Formula string `json:"formula,omitempty"` // origem calculo
	NoTotal bool   `json:"noTotal"`           // entra na soma do Total
	Formato string `json:"formato,omitempty"` // moeda (padrão) | percentual: só para cálculo; o resultado é uma fração mostrada em %
}

const maxContas = 12

var reChaveConta = regexp.MustCompile(`^c[0-9]{1,3}$`)

// chavesFixas são as colunas do layout que uma fórmula pode citar.
var chavesFixas = []string{"cif", "ii", "siscomex", "rodoviario", "marinha", "origem", "armazenagem", "honorarios", "freteIntl", "outros"}

func (r Regras) conta(chave string) (Conta, bool) {
	for _, c := range r.Contas {
		if c.Chave == chave {
			return c, true
		}
	}
	return Conta{}, false
}

// colunaFixa devolve a coluna 1-based de uma chave do layout neste modal; 0 = não existe (marinha no aéreo).
func colunaFixa(modal, chave string) int {
	L := layouts[modal]
	switch strings.ToLower(chave) {
	case "cif":
		return 11
	case "ii":
		return 12
	case "siscomex":
		return 13
	case "rodoviario":
		return L.rodoviario
	case "marinha":
		return L.marinha
	case "origem":
		return L.origem
	case "armazenagem":
		return L.armazenagem
	case "honorarios":
		return L.honorarios
	case "fretintl":
		return L.freteIntl
	case "outros":
		return L.outros
	}
	return 0
}

// ColunaConta é a coluna 1-based da conta neste modal.
func ColunaConta(modal string, c Conta) int { return layouts[modal].pct + c.Pos }

// cabecalhosDe é o cabeçalho do modal com as colunas extras; posições vagas ficam em branco.
func cabecalhosDe(modal string, contas []Conta) []string {
	out := append([]string(nil), cabecalhos[modal]...)
	for _, c := range contas {
		for len(out) < ColunaConta(modal, c) {
			out = append(out, "")
		}
		out[ColunaConta(modal, c)-1] = c.Rotulo
	}
	return out
}

// normalizarContas descarta o que está incompleto ou inválido, gera chave e posição que faltam e só deixa uma
// fórmula citar colunas do layout e contas que vêm antes dela (sem ciclo).
func normalizarContas(in []Conta) []Conta {
	var out []Conta
	chaves, pos := map[string]bool{}, map[int]bool{}
	for _, c := range in {
		if len(out) >= maxContas {
			break
		}
		c.Rotulo = strings.TrimSpace(c.Rotulo)
		c.Palavra, c.Formula = strings.TrimSpace(c.Palavra), strings.TrimSpace(c.Formula)
		if c.Rotulo == "" || (c.Origem != "manual" && c.Origem != "palavra" && c.Origem != "calculo") {
			continue
		}
		if c.Origem != "palavra" {
			c.Palavra, c.Somar = "", false
		}
		if c.Origem != "calculo" {
			c.Formula = ""
		}
		// Percentual não se soma a reais: fica fora do Total.
		if c.Origem != "calculo" || c.Formato != "percentual" {
			c.Formato = ""
		} else {
			c.NoTotal = false
		}
		if c.Origem == "palavra" && c.Palavra == "" {
			continue
		}
		if c.Origem == "calculo" {
			if _, err := compilarFormula(c.Formula, func(id string) bool { return identOk(id, out) }); err != nil {
				continue
			}
		}
		if !reChaveConta.MatchString(c.Chave) || chaves[c.Chave] {
			for i := 1; ; i++ {
				if k := "c" + strconv.Itoa(i); !chaves[k] {
					c.Chave = k
					break
				}
			}
		}
		if c.Pos < 1 || c.Pos > 40 || pos[c.Pos] {
			c.Pos = 1
			for pos[c.Pos] {
				c.Pos++
			}
		}
		chaves[c.Chave], pos[c.Pos] = true, true
		out = append(out, c)
	}
	sort.SliceStable(out, func(a, b int) bool { return out[a].Pos < out[b].Pos })
	return out
}

// identOk: a fórmula pode citar uma coluna do layout ou uma conta anterior a ela.
func identOk(id string, anteriores []Conta) bool {
	for _, k := range chavesFixas {
		if strings.EqualFold(k, id) {
			return true
		}
	}
	for _, c := range anteriores {
		if strings.EqualFold(c.Chave, id) {
			return true
		}
	}
	return false
}

// ---- fórmula: + - * / ( ), números (vírgula ou ponto decimal) e nomes de colunas ----

type no struct {
	op   byte // '#' número, 'v' nome, 'n' negativo, ou + - * /
	num  float64
	id   string
	l, r *no
}

type parser struct {
	s  string
	i  int
	ok func(string) bool
}

func compilarFormula(src string, ok func(string) bool) (*no, error) {
	if strings.TrimSpace(src) == "" {
		return nil, errors.New("a fórmula está vazia")
	}
	p := &parser{s: src, ok: ok}
	n, err := p.soma()
	if err != nil {
		return nil, err
	}
	if p.pular(); p.i < len(p.s) {
		return nil, fmt.Errorf("não entendi %q na fórmula", p.s[p.i:])
	}
	return n, nil
}

func (p *parser) pular() {
	for p.i < len(p.s) && p.s[p.i] == ' ' {
		p.i++
	}
}

func (p *parser) soma() (*no, error) {
	l, err := p.produto()
	for err == nil {
		p.pular()
		if p.i >= len(p.s) || (p.s[p.i] != '+' && p.s[p.i] != '-') {
			break
		}
		op := p.s[p.i]
		p.i++
		var r *no
		if r, err = p.produto(); err == nil {
			l = &no{op: op, l: l, r: r}
		}
	}
	return l, err
}

func (p *parser) produto() (*no, error) {
	l, err := p.unario()
	for err == nil {
		p.pular()
		if p.i >= len(p.s) || (p.s[p.i] != '*' && p.s[p.i] != '/') {
			break
		}
		op := p.s[p.i]
		p.i++
		var r *no
		if r, err = p.unario(); err == nil {
			l = &no{op: op, l: l, r: r}
		}
	}
	return l, err
}

func (p *parser) unario() (*no, error) {
	p.pular()
	if p.i < len(p.s) && p.s[p.i] == '-' {
		p.i++
		x, err := p.unario()
		return &no{op: 'n', l: x}, err
	}
	return p.atomo()
}

func (p *parser) atomo() (*no, error) {
	p.pular()
	if p.i >= len(p.s) {
		return nil, errors.New("a fórmula termina antes do esperado")
	}
	c := p.s[p.i]
	switch {
	case c == '(':
		p.i++
		n, err := p.soma()
		if err != nil {
			return nil, err
		}
		if p.pular(); p.i >= len(p.s) || p.s[p.i] != ')' {
			return nil, errors.New("falta fechar um parêntese")
		}
		p.i++
		return n, nil
	case c >= '0' && c <= '9':
		j := p.i
		for j < len(p.s) && (p.s[j] >= '0' && p.s[j] <= '9' || p.s[j] == ',' || p.s[j] == '.') {
			j++
		}
		v, err := strconv.ParseFloat(strings.ReplaceAll(p.s[p.i:j], ",", "."), 64)
		if err != nil {
			return nil, fmt.Errorf("número inválido: %q", p.s[p.i:j])
		}
		p.i = j
		return &no{op: '#', num: v}, nil
	case c >= 'a' && c <= 'z' || c >= 'A' && c <= 'Z':
		j := p.i
		for j < len(p.s) && (p.s[j] >= 'a' && p.s[j] <= 'z' || p.s[j] >= 'A' && p.s[j] <= 'Z' || p.s[j] >= '0' && p.s[j] <= '9') {
			j++
		}
		id := p.s[p.i:j]
		if !p.ok(id) {
			return nil, fmt.Errorf("coluna desconhecida na fórmula: %q", id)
		}
		p.i = j
		return &no{op: 'v', id: id}, nil
	}
	return nil, fmt.Errorf("não entendi %q na fórmula", p.s[p.i:])
}

// avaliar calcula a fórmula; divisão por zero dá 0, como o IFERROR da fórmula gravada na planilha.
func (n *no) avaliar(val func(string) float64) float64 {
	switch n.op {
	case '#':
		return n.num
	case 'v':
		return val(n.id)
	case 'n':
		return -n.l.avaliar(val)
	}
	a, b := n.l.avaliar(val), n.r.avaliar(val)
	switch n.op {
	case '+':
		return a + b
	case '-':
		return a - b
	case '*':
		return a * b
	}
	if b == 0 || math.IsNaN(a/b) || math.IsInf(a/b, 0) {
		return 0
	}
	return a / b
}

// excel monta o texto da fórmula do Excel; ref devolve a célula de um nome ("" = coluna que não existe: vale 0).
func (n *no) excel(ref func(string) string) string {
	switch n.op {
	case '#':
		return strconv.FormatFloat(n.num, 'f', -1, 64)
	case 'v':
		if c := ref(n.id); c != "" {
			return c
		}
		return "0"
	case 'n':
		return "(-" + n.l.excel(ref) + ")"
	}
	return "(" + n.l.excel(ref) + string(n.op) + n.r.excel(ref) + ")"
}

// FormulaConta é a fórmula gravada na linha de total de um pedido.
func (r Regras) FormulaConta(modal string, c Conta, linha int) string {
	n, err := compilarFormula(c.Formula, func(id string) bool { return identOk(id, r.Contas) })
	if err != nil {
		return "0"
	}
	return "IFERROR(" + n.excel(func(id string) string {
		if col := r.colunaDe(modal, id); col > 0 {
			return cel(col, linha)
		}
		return ""
	}) + ",0)"
}

// colunaDe resolve o nome citado numa fórmula: coluna do layout ou conta extra.
func (r Regras) colunaDe(modal, id string) int {
	if col := colunaFixa(modal, id); col > 0 {
		return col
	}
	for _, c := range r.Contas {
		if strings.EqualFold(c.Chave, id) {
			return ColunaConta(modal, c)
		}
	}
	return 0
}

// ValoresContas devolve o valor de cada conta extra de uma linha de total. col lê a coluna (1-based) da linha:
// manual e palavra vêm da própria célula; cálculo é refeito aqui, porque a fórmula só tem valor em cache depois que o
// Excel abre o arquivo.
func (r Regras) ValoresContas(modal string, col func(int) float64) map[string]float64 {
	out := map[string]float64{}
	for _, c := range r.Contas { // ordem de posição: uma fórmula só cita contas anteriores
		if c.Origem != "calculo" {
			out[c.Chave] = col(ColunaConta(modal, c))
			continue
		}
		n, err := compilarFormula(c.Formula, func(id string) bool { return identOk(id, r.Contas) })
		if err != nil {
			continue
		}
		out[c.Chave] = n.avaliar(func(id string) float64 {
			if v, ok := out[strings.ToLower(id)]; ok {
				return v
			}
			if k := colunaFixa(modal, id); k > 0 {
				return col(k)
			}
			return 0
		})
	}
	return out
}

// SomaExtras é o que as contas marcadas "entra no Total" somam numa linha.
func (r Regras) SomaExtras(modal string, col func(int) float64) float64 {
	var t float64
	v := r.ValoresContas(modal, col)
	for _, c := range r.Contas {
		if c.NoTotal {
			t += v[c.Chave]
		}
	}
	return t
}

// ExtrasDoTexto procura, no texto de uma nota, o valor depois da palavra de cada conta "palavra".
func ExtrasDoTexto(texto string, contas []Conta) map[string]float64 {
	out := map[string]float64{}
	for _, c := range contas {
		if c.Origem != "palavra" {
			continue
		}
		rx, err := regexp.Compile(`(?i)` + regexp.QuoteMeta(c.Palavra) + `[^\d]*([\d.]+,\d{2})`)
		if err != nil {
			continue
		}
		ms := rx.FindAllStringSubmatch(texto, -1)
		if !c.Somar && len(ms) > 1 {
			ms = ms[:1]
		}
		for _, m := range ms {
			out[c.Chave] += ParseBR(m[1])
		}
	}
	return out
}

// TotalExtras soma as contas extras que entram no Total de um pedido, antes de ele ir para a planilha.
func (r Regras) TotalExtras(modal string, s Somas, c Custos) float64 {
	L := layouts[modal]
	cols := map[int]float64{
		11: s.CIF, 12: s.II, 13: s.Siscomex, L.rodoviario: c.Rodoviario, L.origem: c.Origem,
		L.armazenagem: c.Armazenagem, L.honorarios: c.Honorarios, L.freteIntl: c.FreteIntl,
	}
	if L.marinha > 0 {
		cols[L.marinha] = c.Marinha
	}
	for k, v := range c.Extras {
		if ct, ok := r.conta(k); ok {
			cols[ColunaConta(modal, ct)] = v
		}
	}
	return r.SomaExtras(modal, func(i int) float64 { return cols[i] })
}

// aplicarContas grava na planilha (se ela existe) o que as contas pedem; sem planilha só a configuração muda.
func aplicarContas(caminho string, regras Regras, removidas []Conta) error {
	if st, err := os.Stat(caminho); err != nil || st.Size() == 0 {
		return nil
	}
	p, err := AbrirPlanilha(caminho)
	if err != nil {
		return err
	}
	defer p.Close()
	if err := p.GarantirContas(regras, removidas); err != nil {
		return err
	}
	return p.SalvarPlanilha(caminho)
}
