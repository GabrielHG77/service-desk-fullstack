package main

// Planilhas com filtro (Dados > Filtro, ou o filtro de uma tabela do Excel): o filtro esconde linhas. O programa
// retira o filtro antes de ler e antes de gravar, para nenhuma linha ficar de fora nem escondida:
//   - na leitura dos arquivos (SAP e listas BoQ), as linhas escondidas pelo filtro são lidas como as outras e a janela
//     avisa que o arquivo estava filtrado; o arquivo não é mudado;
//   - ao gravar ou excluir numa planilha filtrada, o filtro sai de verdade: as condições do filtro são apagadas (os
//     botões de filtro do cabeçalho ficam) e as linhas que ele escondia voltam a aparecer.

import (
	"archive/zip"
	"bytes"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

var (
	// <autoFilter ref="A1:K90"> ... </autoFilter>, com ou sem prefixo (x:autoFilter), ou <autoFilter ref="..."/>.
	autoFilterTag = regexp.MustCompile(`(?s)<((?:[A-Za-z_][\w.-]*:)?)autoFilter\b([^>]*?)(?:/>|>(.*?)</(?:[A-Za-z_][\w.-]*:)?autoFilter>)`)
	refAttr       = regexp.MustCompile(`\bref="([^"]+)"`)
	sheetPrTag    = regexp.MustCompile(`<(?:[A-Za-z_][\w.-]*:)?sheetPr\b[^>]*>`)
	filterMode    = regexp.MustCompile(`\s+filterMode="(?:1|true)"`)
	rowOpenTag    = regexp.MustCompile(`<(?:[A-Za-z_][\w.-]*:)?row\b[^>]*>`)
	hiddenAttr    = regexp.MustCompile(`\s+hidden="(?:1|true)"`)
	rowNumAttr    = regexp.MustCompile(`\sr="(\d+)"`)
)

// filteredSheet says whether a sheet of a file being read has a filter hiding rows (Excel marks it in the sheetPr at
// the top of the sheet), and how many rows are hidden. Only the start is read when there is no filter.
func filteredSheet(f *zip.File) (bool, int) {
	rc, err := f.Open()
	if err != nil {
		return false, 0
	}
	defer rc.Close()
	start := make([]byte, 8192)
	n, _ := io.ReadFull(rc, start)
	start = start[:n]
	head := start
	if end := bytes.Index(head, []byte("sheetData")); end >= 0 {
		head = head[:end]
	}
	pr := sheetPrTag.Find(head)
	if pr == nil || !filterMode.Match(pr) {
		return false, 0
	}
	rest, _ := io.ReadAll(rc)
	all := append(start, rest...)
	hidden := 0
	for _, tag := range rowOpenTag.FindAll(all, -1) {
		if hiddenAttr.Match(tag) {
			hidden++
		}
	}
	return true, hidden
}

// filterNote is what the window shows for a file read with its filter retirado.
func filterNote(sheet string, hidden int) string {
	rows := "nenhuma linha escondida"
	if hidden == 1 {
		rows = "1 linha escondida pelo filtro"
	} else if hidden > 1 {
		rows = fmt.Sprintf("%d linhas escondidas pelo filtro", hidden)
	}
	return fmt.Sprintf(`A aba "%s" estava filtrada no Excel (%s). O filtro foi retirado para a leitura e todas as linhas foram lidas; o arquivo não foi mudado.`, sheet, rows)
}

// rowsOf is the rows under the header of a range ("A1:K90" -> 2..90).
func rowsOf(ref string) (int, int, bool) {
	_, r1, _, r2, err := tableBounds(strings.ReplaceAll(ref, "$", ""))
	if err != nil {
		return 0, 0, false
	}
	return r1 + 1, r2, true
}

// clearFilter takes the conditions out of the autoFilter of a sheet or table part (the buttons stay). It returns the
// part, the ranges of the filters it found and whether one of them had conditions.
func clearFilter(xml []byte) ([]byte, [][2]int, bool) {
	var ranges [][2]int
	active := false
	out := autoFilterTag.ReplaceAllFunc(xml, func(m []byte) []byte {
		sub := autoFilterTag.FindSubmatch(m)
		if r := refAttr.FindSubmatch(sub[2]); r != nil {
			if a, b, ok := rowsOf(string(r[1])); ok {
				ranges = append(ranges, [2]int{a, b})
			}
		}
		if !bytes.Contains(sub[3], []byte("filterColumn")) && !bytes.Contains(sub[3], []byte("sortState")) {
			return m
		}
		active = active || bytes.Contains(sub[3], []byte("filterColumn"))
		attrs := bytes.TrimRight(sub[2], " \t\r\n/")
		return []byte("<" + string(sub[1]) + "autoFilter" + string(attrs) + "/>")
	})
	return out, ranges, active
}

// unfilterBook retira os filtros de todas as abas de um .xlsx ou .xlsm (o arquivo inteiro na memória): as condições
// saem do filtro da aba e dos filtros das tabelas, e as linhas escondidas dentro deles voltam a aparecer. Devolve o
// arquivo (o mesmo, sem filtros) e as abas que estavam filtradas.
func unfilterBook(data []byte) ([]byte, []string, error) {
	pk, err := packageOf(data)
	if err != nil {
		return data, nil, err
	}
	sheets, _, _, err := pk.book()
	if err != nil {
		return data, nil, err
	}
	changed := map[string][]byte{} // zip name -> new part
	var names []string
	for _, s := range sheets {
		zf := pk.file(s.part)
		if zf == nil {
			continue
		}
		xml, err := readZipFile(zf)
		if err != nil {
			continue
		}
		pr := sheetPrTag.Find(xml)
		mode := pr != nil && filterMode.Match(pr)
		xml2, ranges, active := clearFilter(xml)
		rels, _ := pk.rels(s.part)
		for _, r := range rels {
			if !strings.HasSuffix(r.typ, "/table") {
				continue
			}
			tf := pk.file(r.target)
			if tf == nil {
				continue
			}
			txml, err := readZipFile(tf)
			if err != nil {
				continue
			}
			t2, tr, tActive := clearFilter(txml)
			if r := refAttr.FindSubmatch(tableTagOf(txml)); r != nil {
				if a, b, ok := rowsOf(string(r[1])); ok {
					tr = append(tr, [2]int{a, b})
				}
			}
			if tActive {
				changed[tf.Name] = t2
				active = true
			}
			ranges = append(ranges, tr...)
		}
		if !active && !mode {
			continue
		}
		if pr != nil {
			xml2 = bytes.Replace(xml2, pr, filterMode.ReplaceAll(pr, nil), 1)
		}
		inside := func(n int) bool {
			for _, r := range ranges {
				if n >= r[0] && n <= r[1] {
					return true
				}
			}
			return false
		}
		xml2 = rowOpenTag.ReplaceAllFunc(xml2, func(tag []byte) []byte {
			if !hiddenAttr.Match(tag) {
				return tag
			}
			if m := rowNumAttr.FindSubmatch(tag); m != nil {
				if n, err := strconv.Atoi(string(m[1])); err == nil && inside(n) {
					return hiddenAttr.ReplaceAll(tag, nil)
				}
			}
			return tag
		})
		changed[zf.Name] = xml2
		names = append(names, s.name)
	}
	if len(changed) == 0 {
		return data, nil, nil
	}
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return data, nil, err
	}
	var buf bytes.Buffer
	zw := zip.NewWriter(&buf)
	for _, f := range zr.File {
		part, ok := changed[f.Name]
		if !ok {
			if err := zw.Copy(f); err != nil {
				return data, nil, err
			}
			continue
		}
		w, err := zw.CreateHeader(&zip.FileHeader{Name: f.Name, Method: zip.Deflate, Modified: f.Modified})
		if err != nil {
			return data, nil, err
		}
		if _, err := w.Write(part); err != nil {
			return data, nil, err
		}
	}
	if err := zw.Close(); err != nil {
		return data, nil, err
	}
	return buf.Bytes(), names, nil
}

// tableTagOf is the opening <table ...> tag of a table part, where its ref is.
func tableTagOf(xml []byte) []byte {
	i := bytes.Index(xml, []byte("<table"))
	if i < 0 {
		if i = bytes.Index(xml, []byte(":table ")); i < 0 {
			return nil
		}
	}
	j := bytes.IndexByte(xml[i:], '>')
	if j < 0 {
		return nil
	}
	return xml[i : i+j]
}

func readZipFile(f *zip.File) ([]byte, error) {
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	return io.ReadAll(rc)
}

// openUnfiltered opens a spreadsheet for changing it, with the filters taken out (unfilterBook). It returns the
// sheets that were filtered, for the window to say.
func openUnfiltered(p string) (*excelize.File, []string, error) {
	data, err := os.ReadFile(p)
	if err != nil {
		return nil, nil, err
	}
	clean, names, err := unfilterBook(data)
	if err != nil {
		clean, names = data, nil // not an .xlsx the reader knows: excelize says what is wrong
	}
	f, err := excelize.OpenReader(bytes.NewReader(clean))
	if err != nil {
		return nil, nil, err
	}
	f.Path = p // .xlsm stays .xlsm when saved
	return f, names, nil
}

// unfilteredNote is the sentence for the window after changing a file that was filtered.
func unfilteredNote(p string, sheets []string) string {
	if len(sheets) == 0 {
		return ""
	}
	which := `da aba "` + sheets[0] + `"`
	if len(sheets) > 1 {
		which = `das abas "` + strings.Join(sheets, `", "`) + `"`
	}
	return fmt.Sprintf("%s estava filtrada: o filtro %s foi retirado e todas as linhas aparecem.", filepath.Base(p), which)
}
