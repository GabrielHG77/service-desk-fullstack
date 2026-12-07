package main

// Qual aba ler de cada arquivo: a escolhida à mão para o arquivo (Pick) ou a primeira regra (Rules, na ordem) que
// acha uma aba nele; sem nenhuma, o padrão do app (SAP: a aba Data ou a primeira com as colunas; listas BoQ:
// boqSheet). As regras são para automatizar a escolha em muitos arquivos de uma vez.

import (
	"encoding/json"
	"fmt"
	"strings"
)

// SheetRule is one rule: Kind is "nome" (the sheet is called Text), "contem", "comeca", "termina" (its name contains,
// starts or ends with Text), "coluna" (it has a cell Text in its first 40 rows), "protegida" (the padlock),
// "primeira" or "ultima".
type SheetRule struct {
	Kind string `json:"kind"`
	Text string `json:"text,omitempty"`
}

type sheetSpec struct {
	Pick  string
	Rules []SheetRule
}

// specOf reads the spec from the request: pick (a sheet name) and rules (JSON).
func specOf(pick, rules string) sheetSpec {
	s := sheetSpec{Pick: strings.TrimSpace(pick)}
	if rules != "" {
		json.Unmarshal([]byte(rules), &s.Rules)
	}
	return s
}

func (r SheetRule) describe() string {
	switch r.Kind {
	case "nome":
		return fmt.Sprintf(`a aba se chama "%s"`, r.Text)
	case "contem":
		return fmt.Sprintf(`o nome da aba contém "%s"`, r.Text)
	case "comeca":
		return fmt.Sprintf(`o nome da aba começa com "%s"`, r.Text)
	case "termina":
		return fmt.Sprintf(`o nome da aba termina com "%s"`, r.Text)
	case "coluna":
		return fmt.Sprintf(`a aba tem a coluna "%s"`, r.Text)
	case "protegida":
		return "a aba protegida (com cadeado)"
	case "primeira":
		return "a primeira aba"
	case "ultima":
		return "a última aba"
	}
	return r.Kind
}

// match is the sheet the rule finds in the workbook, or -1.
func (r SheetRule) match(pk *xlsxPackage, sheets []sheetRef, sst []string) int {
	t := normHeader(r.Text)
	for i, s := range sheets {
		n := normHeader(s.name)
		ok := false
		switch r.Kind {
		case "nome":
			ok = t != "" && n == t
		case "contem":
			ok = t != "" && strings.Contains(n, t)
		case "comeca":
			ok = t != "" && strings.HasPrefix(n, t)
		case "termina":
			ok = t != "" && strings.HasSuffix(n, t)
		case "protegida":
			ok = protectedSheet(pk, s)
		case "coluna":
			ok = t != "" && sheetHasCell(pk, s, sst, t)
		case "primeira":
			ok = i == 0
		case "ultima":
			ok = i == len(sheets)-1
		}
		if ok {
			return i
		}
	}
	return -1
}

// sheetHasCell: a cell of the first 40 rows is the text (or the text and a unit, "Pitch (P)" for "pitch").
func sheetHasCell(pk *xlsxPackage, s sheetRef, sst []string, t string) bool {
	f := pk.file(s.part)
	if f == nil {
		return false
	}
	found := false
	eachRow(f, sst, 40, func(_ int, row []rowCell) bool {
		for _, c := range row {
			h := normHeader(c.text())
			if h == t || strings.HasPrefix(h, t+" ") || strings.HasPrefix(h, t+"(") {
				found = true
				return false
			}
		}
		return true
	})
	return found
}

// choose is the sheet the spec picks and why ("escolhida", "regra 2: ..."); -1 leaves it to the app. missing is the
// chosen sheet's name when the file no longer has it.
func (sp sheetSpec) choose(pk *xlsxPackage, sheets []sheetRef, sst []string) (pick int, why, missing string) {
	if sp.Pick != "" {
		if i := sheetNamed(sheets, sp.Pick); i >= 0 {
			return i, "escolhida", ""
		}
		missing = sp.Pick
	}
	for n, r := range sp.Rules {
		if i := r.match(pk, sheets, sst); i >= 0 {
			return i, fmt.Sprintf("regra %d: %s", n+1, r.describe()), missing
		}
	}
	return -1, "", missing
}

// whyText is the sentence for the window about the sheet read.
func whyText(sheet, why, missing string) string {
	out := ""
	if missing != "" {
		out = fmt.Sprintf(`A aba escolhida para este arquivo ("%s") não existe mais nele. `, missing)
	}
	switch {
	case why == "escolhida":
		out += fmt.Sprintf(`Lida a aba "%s", escolhida para este arquivo.`, sheet)
	case strings.HasPrefix(why, "regra"):
		out += fmt.Sprintf(`Lida a aba "%s" pela %s.`, sheet, why)
	}
	return strings.TrimSpace(out)
}

// sheetNamesOf lists the sheets of a file, for the window to offer when the app could not read it.
func sheetNamesOf(p string) []string {
	pk, err := openBook(p)
	if err != nil {
		return nil
	}
	sheets, _, _, err := pk.book()
	if err != nil {
		return nil
	}
	names := make([]string, len(sheets))
	for i, s := range sheets {
		names[i] = s.name
	}
	return names
}
