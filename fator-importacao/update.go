package main

// Autoatualização, no mesmo método do Consolidador CBA: ao abrir, lê dist/version.txt do GitHub (versão e SHA-256 do
// .exe), baixa o .exe novo ao lado do programa como FatorImportacao.atualizacao.exe, confere e troca: na hora, quando
// a pessoa clica em "Reiniciar agora", ou na próxima abertura.

import (
	"bufio"
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/hex"
	"errors"
	"fmt"
	"io"
	"net/http"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"sync"
	"time"
)

// versao é a deste programa; scripts/construir.sh a lê para gerar dist/version.txt.
const versao = "1.6.4"

// baseAtualizacao é onde ficam o .exe publicado e o version.txt (os mesmos arquivos do comando de instalação).
const baseAtualizacao = "https://raw.githubusercontent.com/GabrielHG77/service-desk-fullstack/claude/import-factor-app-8scp90/fator-importacao/dist/"

const (
	exePublicado = "FatorImportacao.exe"
	exePendente  = "FatorImportacao.atualizacao.exe" // download conferido, esperando a troca
	infoPendente = "FatorImportacao.atualizacao.txt" // a versão dele, para nunca trocar por um velho
	exeAntigo    = "FatorImportacao.antigo.exe"      // o programa renomeado enquanto ainda roda
)

// versaoMaisNova diz se a é posterior a b ("1.10.0" vem depois de "1.9.3"); o que não der para ler não é mais novo.
func versaoMaisNova(a, b string) bool {
	pa, pb := partesVersao(a), partesVersao(b)
	if pa == nil || pb == nil {
		return false
	}
	for i := 0; i < 3; i++ {
		if pa[i] != pb[i] {
			return pa[i] > pb[i]
		}
	}
	return false
}

func partesVersao(v string) []int {
	f := strings.Split(strings.TrimSpace(v), ".")
	if len(f) < 2 || len(f) > 3 {
		return nil
	}
	out := make([]int, 3)
	for i, s := range f {
		n, err := strconv.Atoi(s)
		if err != nil || n < 0 {
			return nil
		}
		out[i] = n
	}
	return out
}

// Publicacao é o version.txt: a versão na primeira linha, o SHA-256 (hex) do .exe na segunda.
type Publicacao struct {
	Versao string
	SHA256 string
}

func lerPublicacao(dados []byte) (Publicacao, error) {
	var linhas []string
	sc := bufio.NewScanner(bytes.NewReader(dados))
	for sc.Scan() {
		if t := strings.TrimSpace(sc.Text()); t != "" {
			linhas = append(linhas, t)
		}
	}
	if len(linhas) < 2 || partesVersao(linhas[0]) == nil || len(linhas[1]) != 64 {
		return Publicacao{}, errors.New("version.txt em formato inesperado")
	}
	if _, err := hex.DecodeString(linhas[1]); err != nil {
		return Publicacao{}, errors.New("version.txt em formato inesperado")
	}
	return Publicacao{Versao: linhas[0], SHA256: strings.ToLower(linhas[1])}, nil
}

// baixador copia a url para w; no Windows cai para o curl.exe quando o Go não consegue sair (proxy só do Windows).
type baixador func(ctx context.Context, url string, w io.Writer) error

func baixarHTTP(ctx context.Context, url string, w io.Writer) error {
	req, err := http.NewRequestWithContext(ctx, http.MethodGet, url, nil)
	if err != nil {
		return err
	}
	req.Header.Set("Cache-Control", "no-cache")
	res, err := http.DefaultClient.Do(req)
	if err != nil {
		return err
	}
	defer res.Body.Close()
	if res.StatusCode != http.StatusOK {
		return fmt.Errorf("%s: %s", url, res.Status)
	}
	_, err = io.Copy(w, io.LimitReader(res.Body, 200<<20))
	return err
}

// EstadoAtualizacao é o que a janela mostra.
type EstadoAtualizacao struct {
	Atual    string `json:"atual"`
	Ultima   string `json:"ultima,omitempty"`
	Pronta   bool   `json:"pronta"`             // baixada e conferida: "Reiniciar agora" faz a troca
	Ocupado  bool   `json:"ocupado"`            // conferindo ou baixando
	Anterior string `json:"anterior,omitempty"` // esta abertura veio logo após uma atualização desta versão
	Erro     string `json:"erro,omitempty"`
}

type Atualizador struct {
	dir   string // pasta do programa
	base  string
	baixa baixador

	mu     sync.Mutex
	estado EstadoAtualizacao
}

func novoAtualizador(dir, base string, baixa baixador) *Atualizador {
	return &Atualizador{dir: dir, base: base, baixa: baixa, estado: EstadoAtualizacao{Atual: versao}}
}

func (u *Atualizador) foto() EstadoAtualizacao {
	u.mu.Lock()
	defer u.mu.Unlock()
	return u.estado
}

func (u *Atualizador) set(f func(*EstadoAtualizacao)) {
	u.mu.Lock()
	f(&u.estado)
	u.mu.Unlock()
}

// conferir procura versão nova e, se houver, baixa e confere ao lado do programa.
func (u *Atualizador) conferir(ctx context.Context) {
	u.set(func(s *EstadoAtualizacao) { s.Ocupado, s.Erro = true, "" })
	err := u.baixar(ctx)
	u.set(func(s *EstadoAtualizacao) {
		s.Ocupado = false
		if err != nil {
			s.Erro = err.Error()
		}
	})
}

func (u *Atualizador) baixar(ctx context.Context) error {
	var buf bytes.Buffer
	if err := u.baixa(ctx, u.base+"version.txt", &buf); err != nil {
		return fmt.Errorf("não foi possível ver se há versão nova: %w", err)
	}
	pub, err := lerPublicacao(buf.Bytes())
	if err != nil {
		return err
	}
	u.set(func(s *EstadoAtualizacao) { s.Ultima = pub.Versao })
	if !versaoMaisNova(pub.Versao, versao) {
		return nil
	}
	if v, _ := os.ReadFile(filepath.Join(u.dir, infoPendente)); strings.TrimSpace(string(v)) == pub.Versao {
		if soma, err := sha256Arquivo(filepath.Join(u.dir, exePendente)); err == nil && soma == pub.SHA256 {
			u.set(func(s *EstadoAtualizacao) { s.Pronta = true })
			return nil
		}
	}
	tmp := filepath.Join(u.dir, exePendente+".baixando")
	f, err := os.Create(tmp)
	if err != nil {
		return fmt.Errorf("não foi possível gravar a versão nova na pasta do programa: %w", err)
	}
	h := sha256.New()
	err = u.baixa(ctx, u.base+exePublicado, io.MultiWriter(f, h))
	if cerr := f.Close(); err == nil {
		err = cerr
	}
	if err == nil && hex.EncodeToString(h.Sum(nil)) != pub.SHA256 {
		err = errors.New("o arquivo baixado não confere com o publicado (talvez a publicação ainda esteja chegando); tento de novo na próxima vez")
	}
	if err == nil && !ehExeWindows(tmp) {
		err = errors.New("o arquivo baixado não é um programa do Windows")
	}
	if err != nil {
		os.Remove(tmp)
		return err
	}
	os.Remove(filepath.Join(u.dir, exePendente))
	if err := os.Rename(tmp, filepath.Join(u.dir, exePendente)); err != nil {
		os.Remove(tmp)
		return err
	}
	if err := os.WriteFile(filepath.Join(u.dir, infoPendente), []byte(pub.Versao+"\n"), 0o644); err != nil {
		return err
	}
	u.set(func(s *EstadoAtualizacao) { s.Pronta = true })
	return nil
}

func sha256Arquivo(p string) (string, error) {
	f, err := os.Open(p)
	if err != nil {
		return "", err
	}
	defer f.Close()
	h := sha256.New()
	if _, err := io.Copy(h, f); err != nil {
		return "", err
	}
	return hex.EncodeToString(h.Sum(nil)), nil
}

func ehExeWindows(p string) bool {
	f, err := os.Open(p)
	if err != nil {
		return false
	}
	defer f.Close()
	head := make([]byte, 2)
	_, err = io.ReadFull(f, head)
	return err == nil && string(head) == "MZ"
}

// trocar coloca a atualização que espera no lugar do programa em exe: o programa vira FatorImportacao.antigo.exe
// (o Windows deixa renomear um programa em uso, não apagar) e a atualização assume o nome dele. Devolve false, com
// tudo como estava, quando não há atualização mais nova ou algum rename falha.
func trocar(exe string) (bool, error) {
	dir := filepath.Dir(exe)
	novo := filepath.Join(dir, exePendente)
	v, err := os.ReadFile(filepath.Join(dir, infoPendente))
	if err != nil {
		return false, nil
	}
	if _, err := os.Stat(novo); err != nil || !versaoMaisNova(strings.TrimSpace(string(v)), versao) {
		// Sobra de esta versão ou de uma mais velha: nada a trocar.
		os.Remove(novo)
		os.Remove(filepath.Join(dir, infoPendente))
		return false, nil
	}
	antigo := filepath.Join(dir, exeAntigo)
	os.Remove(antigo)
	if err := os.Rename(exe, antigo); err != nil {
		return false, err
	}
	if err := os.Rename(novo, exe); err != nil {
		os.Rename(antigo, exe)
		return false, err
	}
	os.Remove(filepath.Join(dir, infoPendente))
	return true, nil
}

// vigiar confere agora e a cada seis horas enquanto o app está aberto.
func (u *Atualizador) vigiar() {
	go func() {
		for {
			ctx, cancel := context.WithTimeout(context.Background(), 5*time.Minute)
			u.conferir(ctx)
			cancel()
			time.Sleep(6 * time.Hour)
		}
	}()
}

// limparSobras apaga o que uma atualização pode deixar ao lado do programa.
func limparSobras(dir string) {
	for _, n := range []string{exeAntigo, exePendente + ".baixando"} {
		os.Remove(filepath.Join(dir, n))
	}
}
