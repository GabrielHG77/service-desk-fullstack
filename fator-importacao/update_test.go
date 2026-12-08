package main

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"testing"
)

func TestAtualizacaoBaixaConfereETroca(t *testing.T) {
	exeNovo := []byte("MZ-programa-novo")
	soma := sha256.Sum256(exeNovo)
	publicada := "1.99.0"
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/version.txt":
			w.Write([]byte(publicada + "\n" + hex.EncodeToString(soma[:]) + "\n"))
		case "/" + exePublicado:
			w.Write(exeNovo)
		default:
			http.NotFound(w, r)
		}
	}))
	defer srv.Close()

	dir := t.TempDir()
	exe := filepath.Join(dir, exePublicado)
	os.WriteFile(exe, []byte("MZ-programa-velho"), 0o644)
	u := novoAtualizador(dir, srv.URL+"/", baixarHTTP)

	u.conferir(context.Background())
	if e := u.foto(); !e.Pronta || e.Erro != "" || e.Ultima != publicada {
		t.Fatalf("esperava atualização pronta, veio %+v", e)
	}
	if ok, err := trocar(exe); !ok || err != nil {
		t.Fatalf("troca falhou: %v %v", ok, err)
	}
	if b, _ := os.ReadFile(exe); string(b) != string(exeNovo) {
		t.Fatalf("o programa não foi trocado")
	}
	if b, _ := os.ReadFile(filepath.Join(dir, exeAntigo)); string(b) != "MZ-programa-velho" {
		t.Fatalf("o programa antigo não foi guardado")
	}
	if ok, _ := trocar(exe); ok {
		t.Fatalf("trocou duas vezes")
	}

	// SHA-256 que não confere: nada fica pronto nem sobra arquivo.
	publicada = "1.100.0"
	exeNovo = []byte("MZ-outro-conteudo")
	u2 := novoAtualizador(t.TempDir(), srv.URL+"/", baixarHTTP)
	u2.conferir(context.Background())
	if e := u2.foto(); e.Pronta || e.Erro == "" {
		t.Fatalf("aceitou arquivo com SHA-256 errado: %+v", e)
	}
	if _, err := os.Stat(filepath.Join(u2.dir, exePendente+".baixando")); err == nil {
		t.Fatalf("sobrou download pela metade")
	}
}

func TestVersaoMaisNova(t *testing.T) {
	for _, c := range []struct {
		a, b string
		want bool
	}{{"1.10.0", "1.9.3", true}, {"1.1.0", "1.1.0", false}, {"1.0.9", "1.1.0", false}, {"x", "1.1.0", false}} {
		if got := versaoMaisNova(c.a, c.b); got != c.want {
			t.Errorf("%s vs %s = %v", c.a, c.b, got)
		}
	}
}
