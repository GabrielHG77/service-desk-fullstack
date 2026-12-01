package main

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestVersaoMaisNova(t *testing.T) {
	for _, c := range []struct {
		a, b string
		want bool
	}{
		{"1.8.0", "1.7.1", true}, {"1.10.0", "1.9.3", true}, {"2.0", "1.9.9", true},
		{"1.7.1", "1.7.1", false}, {"1.7.0", "1.7.1", false}, {"x", "1.0.0", false}, {"1.8.0", "", false},
	} {
		if got := newerVersion(c.a, c.b); got != c.want {
			t.Errorf("newerVersion(%q, %q) = %v", c.a, c.b, got)
		}
	}
	if _, err := parseRelease([]byte("1.8.0\nabc\n")); err == nil {
		t.Errorf("version.txt sem o SHA-256 completo foi aceito")
	}
}

// releaseServer publishes exe as the version v, the way dist/ is served from the branch.
func releaseServer(t *testing.T, v string, exe []byte, sum string) *httptest.Server {
	t.Helper()
	if sum == "" {
		h := sha256.Sum256(exe)
		sum = hex.EncodeToString(h[:])
	}
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/version.txt":
			fmt.Fprintf(w, "%s\n%s\n", v, sum)
		case "/ConsolidadorCBA.exe":
			w.Write(exe)
		default:
			http.NotFound(w, r)
		}
	}))
	t.Cleanup(srv.Close)
	return srv
}

func TestAtualizacaoBaixaConfereETroca(t *testing.T) {
	dir := t.TempDir()
	exe := filepath.Join(dir, "ConsolidadorCBA.exe")
	os.WriteFile(exe, []byte("MZ versão de agora"), 0o755)
	novo := []byte("MZ versão nova")
	srv := releaseServer(t, "99.0.0", novo, "")

	u := newUpdater(dir, srv.URL+"/", httpFetch)
	u.check(context.Background())
	st := u.snapshot()
	if !st.Ready || st.Latest != "99.0.0" || st.Error != "" || st.Busy {
		t.Fatalf("estado = %+v", st)
	}
	if got, _ := os.ReadFile(filepath.Join(dir, pendingExe)); string(got) != string(novo) {
		t.Fatalf("download = %q", got)
	}
	// de novo: já está baixada e confere, não baixa outra vez
	u.check(context.Background())
	if !u.snapshot().Ready {
		t.Errorf("a segunda verificação perdeu a versão baixada")
	}

	ok, err := swapIn(exe)
	if err != nil || !ok {
		t.Fatalf("swapIn = %v %v", ok, err)
	}
	if got, _ := os.ReadFile(exe); string(got) != string(novo) {
		t.Errorf("o programa não foi trocado: %q", got)
	}
	if got, _ := os.ReadFile(filepath.Join(dir, oldExe)); string(got) != "MZ versão de agora" {
		t.Errorf("a versão anterior não ficou como antigo: %q", got)
	}
	if _, err := os.Stat(filepath.Join(dir, pendingInfo)); !os.IsNotExist(err) {
		t.Errorf("sobrou o aviso da atualização")
	}
	if ok, _ := swapIn(exe); ok {
		t.Errorf("trocou duas vezes")
	}
}

func TestAtualizacaoNaoTrocaOQueNaoConfere(t *testing.T) {
	dir := t.TempDir()
	exe := filepath.Join(dir, "ConsolidadorCBA.exe")
	os.WriteFile(exe, []byte("MZ agora"), 0o755)

	// o SHA-256 publicado não bate com o arquivo (a publicação chegando pela metade)
	srv := releaseServer(t, "99.0.0", []byte("MZ nova"), strings.Repeat("0", 64))
	u := newUpdater(dir, srv.URL+"/", httpFetch)
	u.check(context.Background())
	if st := u.snapshot(); st.Ready || !strings.Contains(st.Error, "não confere") {
		t.Errorf("estado = %+v", st)
	}
	if entries, _ := os.ReadDir(dir); len(entries) != 1 {
		t.Errorf("ficaram arquivos na pasta: %v", entries)
	}

	// a versão publicada é a mesma: nada a fazer
	same := releaseServer(t, version, []byte("MZ igual"), "")
	u = newUpdater(dir, same.URL+"/", httpFetch)
	u.check(context.Background())
	if st := u.snapshot(); st.Ready || st.Error != "" || st.Latest != version {
		t.Errorf("mesma versão: %+v", st)
	}

	// um arquivo que não é programa do Windows
	notExe := releaseServer(t, "99.0.0", []byte("<html>"), "")
	u = newUpdater(dir, notExe.URL+"/", httpFetch)
	u.check(context.Background())
	if st := u.snapshot(); st.Ready || !strings.Contains(st.Error, "não é um programa") {
		t.Errorf("não-programa: %+v", st)
	}

	// uma atualização velha esquecida na pasta não entra no lugar do programa
	os.WriteFile(filepath.Join(dir, pendingExe), []byte("MZ velha"), 0o755)
	os.WriteFile(filepath.Join(dir, pendingInfo), []byte("1.0.0\n"), 0o644)
	if ok, err := swapIn(exe); ok || err != nil {
		t.Errorf("trocou por uma versão mais velha: %v %v", ok, err)
	}
	if got, _ := os.ReadFile(exe); string(got) != "MZ agora" {
		t.Errorf("o programa mudou: %q", got)
	}
}

func TestEndpointDaAtualizacao(t *testing.T) {
	a, h := newTestApp(t, &fakeDesk{})
	if w := do(h, a, "GET", "/api/update", nil, true); w.Code != 200 || !strings.Contains(w.Body.String(), `"current":"`+version+`"`) || !strings.Contains(w.Body.String(), `"disabled":true`) {
		t.Errorf("GET /api/update = %d %s", w.Code, w.Body.String())
	}
	if w := do(h, a, "POST", "/api/update/aplicar", nil, true); w.Code != 409 {
		t.Errorf("aplicar sem atualização = %d", w.Code)
	}
	restarted := false
	a.restart = func() error { restarted = true; return nil }
	a.updates.set(func(s *updateState) { s.Ready = true })
	if w := do(h, a, "POST", "/api/update/aplicar", nil, true); w.Code != 200 || !restarted {
		t.Errorf("aplicar = %d, reiniciou %v", w.Code, restarted)
	}
	// o "Atualizar o app sozinho" dos Ajustes fica guardado
	if w := do(h, a, "PUT", "/api/config", strings.NewReader(`{"autoUpdate":false}`), true); w.Code != 200 {
		t.Fatalf("put config: %d", w.Code)
	}
	if newApp(a.host, a.cfgPath, &fakeDesk{}).config().updatesOn() {
		t.Errorf("autoUpdate desligado não ficou guardado")
	}
}
