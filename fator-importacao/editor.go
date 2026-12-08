package main

import (
	"errors"
	"fmt"
	"os"
	"regexp"
	"strconv"
	"strings"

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
