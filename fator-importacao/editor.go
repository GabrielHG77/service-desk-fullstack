package main

import (
	"errors"
	"fmt"
	"os"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

// LinhaAba é uma linha da planilha como o app mostra: valores em texto, no
// mesmo número de colunas do cabeçalho.
type LinhaAba struct {
	Linha int      `json:"linha"` // número da linha no arquivo, 1-based
	NRef  string   `json:"nref"`
	Total bool     `json:"total"` // linha de total do pedido (Modal preenchido, Mercadoria vazia)
	V     []string `json:"v"`
}

type Aba struct {
	Modal       string     `json:"modal"`
	Cabecalho   []string   `json:"cabecalho"`
	Calculadas  []int      `json:"calculadas"`  // colunas 1-based que o app calcula e não deixa editar
	Percentuais []int      `json:"percentuais"` // colunas mostradas em % (o Percentual e as contas de formato percentual)
	Linhas      []LinhaAba `json:"linhas"`
	Aviso       string     `json:"aviso,omitempty"`
}

func modalValido(m string) bool { return m == "AIR" || m == "SEA" }

// LerAba devolve a aba inteira para a tela de planilha. Total e Percentual são
// recalculados aqui, pelo mesmo motivo do LerConsolidado: a fórmula só tem
// valor em cache depois que o Excel abre o arquivo.
func LerAba(caminho, modal string, regras Regras) (*Aba, error) {
	if !modalValido(modal) {
		return nil, fmt.Errorf("modal desconhecido: %q", modal)
	}
	L := layouts[modal]
	out := &Aba{Modal: modal, Cabecalho: cabecalhosDe(modal, regras.Contas), Calculadas: []int{L.total, L.pct}, Linhas: []LinhaAba{}}
	out.Percentuais = []int{L.pct}
	for _, c := range regras.Contas {
		if c.Origem == "calculo" {
			out.Calculadas = append(out.Calculadas, ColunaConta(modal, c))
			if c.Formato == "percentual" {
				out.Percentuais = append(out.Percentuais, ColunaConta(modal, c))
			}
		}
	}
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
	if i, _ := f.GetSheetIndex(modal); i == -1 {
		out.Aviso = "a aba " + modal + " não existe na planilha"
		return out, nil
	}
	linhas, err := f.GetRows(modal, excelize.Options{RawCellValue: true})
	if err != nil {
		return nil, err
	}
	cols := regras.ColunasFixas(modal)
	n := len(out.Cabecalho)
	for i, l := range linhas {
		if i == 0 {
			continue
		}
		nref := strings.TrimSpace(celDa(l, 1))
		if nref == "" {
			continue
		}
		v := make([]string, n)
		for c := 1; c <= n; c++ {
			v[c-1] = celDa(l, c)
		}
		if d, ok := dataCrua(v[1]); ok {
			v[1] = d.Format("02/01/2006")
		}
		total := strings.TrimSpace(v[6]) != "" && strings.TrimSpace(v[7]) == ""
		if total {
			var soma float64
			for _, c := range cols {
				soma += numCru(v[c-1])
			}
			vc := regras.ValoresContas(modal, func(c int) float64 { return numCru(v[c-1]) })
			for _, ct := range regras.Contas {
				col := ColunaConta(modal, ct)
				if ct.Origem == "calculo" {
					v[col-1] = strconv.FormatFloat(vc[ct.Chave], 'f', -1, 64)
				}
				if ct.NoTotal {
					soma += vc[ct.Chave]
				}
			}
			v[L.total-1] = strconv.FormatFloat(soma, 'f', -1, 64)
			if cif := numCru(v[10]); cif > 0 {
				v[L.pct-1] = strconv.FormatFloat(soma/cif, 'f', -1, 64)
			} else {
				v[L.pct-1] = ""
			}
		}
		out.Linhas = append(out.Linhas, LinhaAba{Linha: i + 1, NRef: nref, Total: total, V: v})
	}
	return out, nil
}

type EditaCelula struct {
	Modal string `json:"modal"`
	Linha int    `json:"linha"`
	Col   int    `json:"col"`
	NRef  string `json:"nref"` // confere que a linha ainda é a que a tela mostrou
	Valor string `json:"valor"`
}

var reNumeroBR = regexp.MustCompile(`^-?[0-9.]*,?[0-9]*$`)

// Colunas de texto no layout comum aos dois modais; a data é a 2.
var colunasTexto = map[int]bool{3: true, 4: true, 5: true, 6: true, 7: true, 8: true, 10: true}

// EditarCelula grava um valor digitado na tela. Não mexe em N/Ref. (é a chave
// que impede regravação) nem em Total/Percentual (são fórmulas). Antes de
// sobrescrever, SalvarPlanilha guarda o .bak.xlsx.
func EditarCelula(caminho string, e EditaCelula, regras Regras) error {
	if !modalValido(e.Modal) {
		return fmt.Errorf("modal desconhecido: %q", e.Modal)
	}
	L := layouts[e.Modal]
	n := len(cabecalhosDe(e.Modal, regras.Contas))
	for _, ct := range regras.Contas {
		if ct.Origem == "calculo" && e.Col == ColunaConta(e.Modal, ct) {
			return errors.New("essa coluna é calculada por fórmula; mude a fórmula na aba Regras de cálculo")
		}
	}
	switch {
	case e.Linha < 2:
		return errors.New("linha inválida")
	case e.Col < 2 || e.Col > n:
		return errors.New("coluna inválida")
	case e.Col == 7:
		return errors.New("a coluna Modal separa linha de material de linha de total; não edite")
	case e.Col == L.total || e.Col == L.pct:
		return errors.New("Total e Percentual são calculados; edite as colunas de custo")
	}
	if st, err := os.Stat(caminho); err != nil || st.Size() == 0 {
		return errors.New("a planilha não existe ou está vazia")
	}
	p, err := AbrirPlanilha(caminho)
	if err != nil {
		return err
	}
	defer p.Close()

	if atual, _ := p.f.GetCellValue(e.Modal, cel(1, e.Linha)); strings.TrimSpace(atual) != strings.TrimSpace(e.NRef) {
		return errors.New("a planilha mudou desde que a tela abriu; atualize e tente de novo")
	}

	// Mercadoria preenchida numa linha de total a transformaria em linha de material.
	if modal, _ := p.f.GetCellValue(e.Modal, cel(7, e.Linha)); e.Col == 8 && strings.TrimSpace(modal) != "" {
		return errors.New("a linha de total não tem Mercadoria; não edite essa célula")
	}

	c := cel(e.Col, e.Linha)
	valor := strings.TrimSpace(e.Valor)
	switch {
	case valor == "":
		err = p.f.SetCellValue(e.Modal, c, nil)
	case e.Col == 2:
		d, ok := ParseDataBR(valor)
		if !ok {
			return errors.New("data inválida: use dia/mês/ano, por exemplo 03/08/2026")
		}
		if err = p.f.SetCellValue(e.Modal, c, d); err == nil {
			err = p.f.SetCellStyle(e.Modal, c, c, p.estData)
		}
	case colunasTexto[e.Col]:
		err = p.f.SetCellStr(e.Modal, c, valor)
	default:
		sem := strings.ReplaceAll(valor, " ", "")
		if !reNumeroBR.MatchString(sem) || !strings.ContainsAny(sem, "0123456789") {
			return errors.New("número inválido: use o formato 1.234,56")
		}
		v := ParseBR(sem)
		if e.Col == 9 { // Qtde não é dinheiro
			err = p.f.SetCellFloat(e.Modal, c, v, -1, 64)
		} else {
			p.moeda(e.Modal, e.Col, e.Linha, v)
		}
	}
	if err != nil {
		return err
	}
	return p.SalvarPlanilha(caminho)
}

// AlteraLinhas é uma mudança de estrutura feita na tela: excluir uma linha de material, excluir um pedido inteiro,
// acrescentar um item a um pedido ou criar um pedido novo à mão.
type AlteraLinhas struct {
	Modal string `json:"modal"`
	Op    string `json:"op"` // excluir-linha | excluir-pedido | novo-item | novo-pedido
	Linha int    `json:"linha"`
	NRef  string `json:"nref"`
}

// AlterarLinhas aplica a mudança e refaz as fórmulas das linhas de total, porque excluir ou inserir linha desloca o
// número da linha que cada fórmula cita. Antes de gravar, SalvarPlanilha guarda o .bak.xlsx.
func AlterarLinhas(caminho string, a AlteraLinhas, regras Regras) error {
	if !modalValido(a.Modal) {
		return fmt.Errorf("modal desconhecido: %q", a.Modal)
	}
	a.NRef = strings.TrimSpace(a.NRef)
	if a.NRef == "" || len(a.NRef) > 60 || strings.ContainsAny(a.NRef, "\r\n\t") {
		return errors.New("informe a N/Ref. do pedido")
	}
	if st, err := os.Stat(caminho); err != nil || st.Size() == 0 {
		return errors.New("a planilha não existe ou está vazia")
	}
	p, err := AbrirPlanilha(caminho)
	if err != nil {
		return err
	}
	defer p.Close()

	texto := func(col int) string {
		v, _ := p.f.GetCellValue(a.Modal, cel(col, a.Linha))
		return strings.TrimSpace(v)
	}
	confere := func() error {
		if a.Linha < 2 || texto(1) != a.NRef {
			return errors.New("a planilha mudou desde que a tela abriu; atualize e tente de novo")
		}
		return nil
	}
	switch a.Op {
	case "excluir-linha":
		if err := confere(); err != nil {
			return err
		}
		if texto(8) == "" {
			return errors.New("essa é a linha de total do pedido; use \"Excluir pedido\" para tirar o pedido todo")
		}
		if err := p.f.RemoveRow(a.Modal, a.Linha); err != nil {
			return err
		}
	case "excluir-pedido":
		if !p.NRefsExistentes(a.Modal)[a.NRef] {
			return errors.New("pedido não encontrado na planilha")
		}
		p.RemoverNRefs(a.Modal, map[string]bool{a.NRef: true})
	case "novo-item":
		if err := confere(); err != nil {
			return err
		}
		if texto(7) == "" || texto(8) != "" {
			return errors.New("o item novo entra antes da linha de total do pedido")
		}
		if err := p.f.InsertRows(a.Modal, a.Linha, 1); err != nil {
			return err
		}
		p.f.SetCellStr(a.Modal, cel(1, a.Linha), a.NRef)
		p.f.SetCellStr(a.Modal, cel(4, a.Linha), texto4(p, a.Modal, a.Linha+1)) // Ref. Cliente do pedido; a linha de total desceu uma
		p.f.SetCellStr(a.Modal, cel(8, a.Linha), "(novo item)")
		if d, err := p.f.GetCellValue(a.Modal, cel(2, a.Linha-1), excelize.Options{RawCellValue: true}); err == nil && d != "" && texto1(p, a.Modal, a.Linha-1) == a.NRef {
			if f, err := strconv.ParseFloat(d, 64); err == nil {
				p.f.SetCellValue(a.Modal, cel(2, a.Linha), f)
				p.f.SetCellStyle(a.Modal, cel(2, a.Linha), cel(2, a.Linha), p.estData)
			}
		}
	case "novo-pedido":
		if p.NRefsExistentes(a.Modal)[a.NRef] {
			return errors.New("já existe um pedido com essa N/Ref. nessa aba")
		}
		ped := &Pedido{Alvo: Alvo{Modal: a.Modal, NRef: a.NRef},
			Itens: []Item{{Descricao: "(novo item)", Data: time.Now(), TemData: true}}}
		if err := p.GravarPedido(ped, regras); err != nil {
			return err
		}
	default:
		return fmt.Errorf("operação desconhecida: %q", a.Op)
	}
	if err := p.GarantirContas(regras, nil); err != nil {
		return err
	}
	return p.SalvarPlanilha(caminho)
}

func texto4(p *Planilha, modal string, linha int) string {
	v, _ := p.f.GetCellValue(modal, cel(4, linha))
	return v
}

func texto1(p *Planilha, modal string, linha int) string {
	v, _ := p.f.GetCellValue(modal, cel(1, linha))
	return strings.TrimSpace(v)
}
