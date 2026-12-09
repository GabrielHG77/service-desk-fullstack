// Fator de importação para Windows: varre as pastas de pedidos, lê as notas de
// débito e consolida em ConsolidadoPath.xlsx. Serve a tela em 127.0.0.1 e abre
// numa janela própria do Edge ou do Chrome, como o mqtt-panel faz.
package main

import (
	"embed"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"log"
	"net"
	"net/http"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"
)

//go:embed ui.html
var assets embed.FS

const raizPadrao = `Y:\BR10\Procurement\Public\Teste fator importação\`

type Config struct {
	Raiz     string   `json:"raiz"`
	Planilha string   `json:"planilha,omitempty"`
	Faixa    *Faixa   `json:"faixa,omitempty"`
	Custo    []string `json:"custo,omitempty"`
	Contas   []Conta  `json:"contas,omitempty"` // colunas extras (contas.go)
	// Ordem em que a aba Planilha mostra as colunas, por modal (números 1-based). Só a tela; o .xlsx não muda.
	Ordem map[string][]int `json:"ordem,omitempty"`
}

// Regras devolve a faixa e os componentes escolhidos, caindo no padrão do
// levantamento quando a configuração não diz nada.
func (c Config) Regras() Regras {
	r := RegrasPadrao()
	if c.Faixa != nil {
		r.Faixa = *c.Faixa
	}
	if len(c.Custo) > 0 {
		r.Custo = c.Custo
	}
	r.Contas = c.Contas
	return r.Normalizar()
}

var (
	appDir     string
	configPath string
	raizFlag   string

	ultimoPing atomic.Int64

	atualizador *Atualizador // autoatualização (update.go); nil quando roda por `go run`
	ouvinte     net.Listener // para soltar a porta antes de abrir a versão nova
	reiniciando atomic.Bool

	mu        sync.Mutex // uma consolidação por vez: duas em paralelo corromperiam a planilha
	historico []*Execucao
	proximoID = 1
)

// O histórico fica em disco para sobreviver a fechar e reabrir o app. Guarda as
// últimas execuções inteiras; as linhas de material não entram (Pedido.Itens é
// `json:"-"`), então o arquivo fica pequeno.
const maxHistorico = 20

func caminhoHistorico() string { return filepath.Join(appDir, "historico.json") }

func carregarHistorico() {
	b, err := os.ReadFile(caminhoHistorico())
	if err != nil {
		return // primeira execução: começa vazio
	}
	var lido []*Execucao
	if err := json.Unmarshal(b, &lido); err != nil {
		log.Printf("histórico ilegível, começando vazio: %v", err)
		return
	}
	historico = lido
	for _, h := range historico {
		if n, err := strconv.Atoi(h.ID); err == nil && n >= proximoID {
			proximoID = n + 1
		}
	}
}

func salvarHistorico() {
	if len(historico) > maxHistorico {
		historico = historico[len(historico)-maxHistorico:]
	}
	b, err := json.MarshalIndent(historico, "", " ")
	if err != nil {
		return
	}
	// Grava em .tmp e renomeia: desligar no meio não deixa o arquivo pela metade.
	tmp := caminhoHistorico() + ".tmp"
	if err := os.WriteFile(tmp, b, 0o644); err != nil {
		log.Printf("não deu para gravar o histórico: %v", err)
		return
	}
	if err := os.Rename(tmp, caminhoHistorico()); err != nil {
		log.Printf("não deu para gravar o histórico: %v", err)
	}
}

type Execucao struct {
	ID        string     `json:"id"`
	Quando    string     `json:"quando"`
	DryRun    bool       `json:"dryRun"`
	Resultado *Resultado `json:"resultado,omitempty"`
	Texto     string     `json:"texto"`
}

// lerConfigBruta devolve o que está gravado. `planilha` ausente significa
// "derivar da raiz": assim trocar a raiz não deixa a planilha apontando para a
// pasta antiga.
func lerConfigBruta() Config {
	c := Config{Raiz: raizPadrao}
	if b, err := os.ReadFile(configPath); err == nil {
		_ = json.Unmarshal(b, &c)
	}
	if raizFlag != "" {
		c.Raiz = raizFlag
	}
	return c
}

func lerConfig() Config {
	c := lerConfigBruta()
	switch {
	case c.Planilha == "":
		c.Planilha = filepath.Join(c.Raiz, "ConsolidadoPath.xlsx")
	case !filepath.IsAbs(c.Planilha):
		c.Planilha = filepath.Join(c.Raiz, c.Planilha)
	}
	return c
}

func gravarConfig(c Config) error {
	b, err := json.MarshalIndent(c, "", "  ")
	if err != nil {
		return err
	}
	return os.WriteFile(configPath, b, 0o644)
}

type MesResumo struct {
	Mes        string `json:"mes"`
	Ano        string `json:"ano,omitempty"` // só quando o nome da pasta não traz o ano
	chave      string // "2026-11": ordena os meses pelo calendário
	Total      int    `json:"total"`
	Existentes int    `json:"existentes"`
	Novos      int    `json:"novos"`
}

type HistResumo struct {
	ID          string `json:"id"`
	Quando      string `json:"quando"`
	DryRun      bool   `json:"dryRun"`
	Adicionados int    `json:"adicionados"`
	Pulados     int    `json:"pulados"`
	Erros       int    `json:"erros"`
}

func estado() map[string]any {
	c := lerConfig()
	var problemas []string

	dados := filepath.Join(c.Raiz, "dados")
	var alvos []Alvo
	// Caminho errado não pode parecer "nada a fazer": a tela ficaria vazia.
	if _, err := os.Stat(dados); err != nil {
		if errors.Is(err, os.ErrNotExist) {
			problemas = append(problemas, fmt.Sprintf("a pasta %s não existe", dados))
		} else {
			problemas = append(problemas, fmt.Sprintf("não deu para ler %s: %v", dados, err))
		}
	} else {
		alvos = Varrer(c.Raiz)
	}

	jaNaPlanilha := map[string]map[string]bool{"AIR": {}, "SEA": {}}
	if pl, err := AbrirPlanilha(c.Planilha); err != nil {
		problemas = append(problemas, fmt.Sprintf("planilha de destino: %v", err))
	} else {
		jaNaPlanilha["AIR"] = pl.NRefsExistentes("AIR")
		jaNaPlanilha["SEA"] = pl.NRefsExistentes("SEA")
		pl.Close()
	}

	porMes := map[string]*MesResumo{}
	for _, a := range alvos {
		m, ok := porMes[a.Mes]
		if !ok {
			m = &MesResumo{Mes: a.Mes}
			m.chave, m.Ano = periodoDaPasta(a.Mes, time.Now())
			porMes[a.Mes] = m
		}
		m.Total++
		if jaNaPlanilha[a.Modal][a.NRef] {
			m.Existentes++
		} else {
			m.Novos++
		}
	}
	meses := make([]*MesResumo, 0, len(porMes))
	for _, m := range porMes {
		meses = append(meses, m)
	}
	sort.Slice(meses, func(i, j int) bool {
		a, b := meses[i], meses[j]
		if (a.chave == "") != (b.chave == "") {
			return b.chave == "" // nome que não é mês vai para o fim
		}
		if a.chave != b.chave {
			return a.chave < b.chave
		}
		return a.Mes < b.Mes
	})

	hist := []HistResumo{}
	for i := len(historico) - 1; i >= 0; i-- {
		h := historico[i]
		hist = append(hist, HistResumo{h.ID, h.Quando, h.DryRun,
			len(h.Resultado.Adicionados), len(h.Resultado.Pulados), len(h.Resultado.Erros)})
	}

	var erro any
	if len(problemas) > 0 {
		erro = strings.Join(problemas, " · ")
	}
	// `ultima` deixa a tela voltar preenchida depois de fechar e reabrir o app.
	var ultima *Execucao
	if len(historico) > 0 {
		ultima = historico[len(historico)-1]
	}
	return map[string]any{
		"cfg": c, "erro": erro, "faixa": c.Regras().Faixa, "meses": meses,
		"historico": hist, "ultima": ultima,
		"regras": c.Regras(), "componentes": Componentes,
	}
}

func relatorio(r *Resultado, c Config, quando string) string {
	cab := "Execução " + quando
	if r.DryRun {
		cab += " (conferência, nada gravado)"
	}
	L := []string{cab,
		"Pasta de dados: " + filepath.Join(c.Raiz, "dados"),
		"Planilha: " + c.Planilha, "",
		fmt.Sprintf("Adicionados: %d · Pulados (já na planilha): %d · Pastas com erro: %d",
			len(r.Adicionados), len(r.Pulados), len(r.Erros)), ""}

	for _, m := range []string{"AIR", "SEA"} {
		t := r.Totais[m]
		if t.Pedidos == 0 {
			continue
		}
		L = append(L, fmt.Sprintf("%s: %d pedidos, %d linhas de material, CIF R$ %s, custo R$ %s, fator ponderado %s, fator logístico %s",
			m, t.Pedidos, t.Linhas, FmtBRL(t.CIF), FmtBRL(t.Total), FmtPct(t.FatorPonderado), FmtPct(t.FatorLogistico)))
	}
	if len(r.Erros) > 0 {
		L = append(L, "", "Pastas que falharam:")
		for _, e := range r.Erros {
			L = append(L, "  "+e.Pasta+" -> "+e.Motivo)
		}
	}
	var pend []string
	for _, p := range r.Adicionados {
		for _, m := range p.Pendencias {
			pend = append(pend, fmt.Sprintf("  %s [%s]: %s", p.NRef, p.Modal, m))
		}
	}
	if len(pend) > 0 {
		L = append(L, "", "Gravados com pendência (complete na aba Planilha):")
		L = append(L, pend...)
	}
	var falhasPdf []string
	for _, p := range r.Adicionados {
		for _, f := range p.PDFs.Falhas {
			falhasPdf = append(falhasPdf, fmt.Sprintf("  %s: %s -> %s", p.NRef, f.Arquivo, f.Motivo))
		}
	}
	if len(falhasPdf) > 0 {
		L = append(L, "", "PDFs que não abriram (pedido gravado sem eles):")
		L = append(L, falhasPdf...)
	}
	if len(r.Avisos) > 0 {
		f := c.Regras().Faixa
		L = append(L, "", fmt.Sprintf("Fora da faixa %s–%s (fator alto em pedido pequeno é esperado):",
			FmtPct(f.Min), FmtPct(f.Max)))
		for _, a := range r.Avisos {
			L = append(L, fmt.Sprintf("  %s [%s] CIF R$ %s -> %s", a.NRef, a.Modal, FmtBRL(a.CIF), FmtPct(a.Fator)))
		}
	}
	return strings.Join(L, "\n")
}

type pedidoRodar struct {
	Meses       []string `json:"meses"`
	DryRun      bool     `json:"dryRun"`
	Reprocessar bool     `json:"reprocessar"`
}

func rodar(req pedidoRodar) (*Execucao, error) {
	mu.Lock()
	defer mu.Unlock()

	c := lerConfig()
	quando := time.Now().Format("2006-01-02 15:04:05")
	r, err := Consolidar(OpcoesConsolidar{
		Raiz: c.Raiz, Planilha: c.Planilha,
		Meses: req.Meses, DryRun: req.DryRun, Reprocessar: req.Reprocessar,
		Regras: c.Regras(),
	})
	if err != nil {
		return nil, err
	}
	e := &Execucao{
		ID: strconv.Itoa(proximoID), Quando: quando,
		DryRun: r.DryRun, Resultado: r, Texto: relatorio(r, c, quando),
	}
	proximoID++
	historico = append(historico, e)
	salvarHistorico()

	// Log em arquivo é um extra: não pode derrubar a execução.
	dir := filepath.Join(appDir, "logs")
	if err := os.MkdirAll(dir, 0o755); err == nil {
		nome := "run-" + strings.NewReplacer(":", "-", " ", "-").Replace(quando) + ".txt"
		_ = os.WriteFile(filepath.Join(dir, nome), []byte(e.Texto), 0o644)
	}
	return e, nil
}

func escreverJSON(w http.ResponseWriter, code int, v any) {
	w.Header().Set("Content-Type", "application/json; charset=utf-8")
	w.WriteHeader(code)
	_ = json.NewEncoder(w).Encode(v)
}

func erroJSON(w http.ResponseWriter, code int, msg string) {
	escreverJSON(w, code, map[string]string{"erro": msg})
}

func handler() http.Handler {
	html, _ := assets.ReadFile("ui.html")
	mux := http.NewServeMux()

	mux.HandleFunc("GET /{$}", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "text/html; charset=utf-8")
		_, _ = w.Write(html)
	})
	// Sinal de vida da janela, e marca que quem atende nesta porta somos nós.
	mux.HandleFunc("GET /api/vivo", func(w http.ResponseWriter, r *http.Request) {
		ultimoPing.Store(time.Now().Unix())
		w.Header().Set("X-Fator-Importacao", "1")
		w.WriteHeader(http.StatusNoContent)
	})
	// Autoatualização: o que há de novo e "Reiniciar agora".
	mux.HandleFunc("GET /api/atualizacao", func(w http.ResponseWriter, r *http.Request) {
		if atualizador == nil {
			escreverJSON(w, http.StatusOK, EstadoAtualizacao{Atual: versao})
			return
		}
		escreverJSON(w, http.StatusOK, atualizador.foto())
	})
	mux.HandleFunc("POST /api/atualizacao/aplicar", func(w http.ResponseWriter, r *http.Request) {
		if err := reiniciarNaVersaoNova(); err != nil {
			escreverJSON(w, http.StatusConflict, map[string]string{"erro": err.Error()})
			return
		}
		escreverJSON(w, http.StatusOK, map[string]string{})
	})
	mux.HandleFunc("GET /api/estado", func(w http.ResponseWriter, r *http.Request) {
		escreverJSON(w, http.StatusOK, estado())
	})
	mux.HandleFunc("POST /api/config", func(w http.ResponseWriter, r *http.Request) {
		var body Config
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		c := lerConfigBruta()
		if raiz := strings.TrimSpace(body.Raiz); raiz != "" {
			c.Raiz = raiz
			if strings.TrimSpace(body.Planilha) == "" {
				c.Planilha = "" // volta a derivar da raiz nova
			}
		}
		if pl := strings.TrimSpace(body.Planilha); pl != "" {
			c.Planilha = pl
		}
		if err := gravarConfig(c); err != nil {
			erroJSON(w, http.StatusInternalServerError, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, estado())
	})
	mux.HandleFunc("POST /api/regras", func(w http.ResponseWriter, r *http.Request) {
		var body Regras
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		n := body.Normalizar()
		c := lerConfigBruta()
		c.Faixa, c.Custo = &n.Faixa, n.Custo
		if err := gravarConfig(c); err != nil {
			erroJSON(w, http.StatusInternalServerError, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, estado())
	})
	// Contas extras: salva a lista e põe a planilha de acordo (cabeçalhos, fórmulas, colunas removidas).
	mux.HandleFunc("POST /api/contas", func(w http.ResponseWriter, r *http.Request) {
		var body []Conta
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		c := lerConfigBruta()
		antes := c.Regras().Contas
		novas := normalizarContas(body)
		if len(novas) != len(body) {
			erroJSON(w, http.StatusBadRequest, "alguma conta está incompleta ou com fórmula inválida (nome, palavra ou fórmula)")
			return
		}
		var removidas []Conta
		for _, a := range antes {
			achou := false
			for _, n := range novas {
				achou = achou || n.Chave == a.Chave
			}
			if !achou {
				removidas = append(removidas, a)
			}
		}
		mu.Lock()
		defer mu.Unlock()
		reg := c.Regras()
		reg.Contas = novas
		if err := aplicarContas(lerConfig().Planilha, reg, removidas); err != nil {
			erroJSON(w, http.StatusConflict, err.Error())
			return
		}
		c.Contas = novas
		if err := gravarConfig(c); err != nil {
			erroJSON(w, http.StatusInternalServerError, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, estado())
	})
	// Excluir linha ou pedido, acrescentar item, criar pedido à mão.
	mux.HandleFunc("POST /api/linha", func(w http.ResponseWriter, r *http.Request) {
		var body AlteraLinhas
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		mu.Lock()
		defer mu.Unlock()
		c := lerConfig()
		if err := AlterarLinhas(c.Planilha, body, c.Regras()); err != nil {
			erroJSON(w, http.StatusConflict, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, map[string]string{})
	})
	mux.HandleFunc("POST /api/ordem", func(w http.ResponseWriter, r *http.Request) {
		var body struct {
			Modal string `json:"modal"`
			Ordem []int  `json:"ordem"`
		}
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil || !modalValido(body.Modal) {
			erroJSON(w, http.StatusBadRequest, "pedido inválido")
			return
		}
		c := lerConfigBruta()
		n := len(cabecalhosDe(body.Modal, c.Regras().Contas))
		vistos := map[int]bool{}
		for _, k := range body.Ordem {
			if k < 1 || k > n || vistos[k] {
				erroJSON(w, http.StatusBadRequest, "ordem inválida")
				return
			}
			vistos[k] = true
		}
		if len(body.Ordem) != n {
			erroJSON(w, http.StatusBadRequest, "ordem inválida")
			return
		}
		if c.Ordem == nil {
			c.Ordem = map[string][]int{}
		}
		c.Ordem[body.Modal] = body.Ordem
		if err := gravarConfig(c); err != nil {
			erroJSON(w, http.StatusInternalServerError, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, estado())
	})
	// Tudo que já está na planilha, para os gráficos — não só a última execução.
	mux.HandleFunc("GET /api/planilha", func(w http.ResponseWriter, r *http.Request) {
		c := lerConfig()
		res, err := LerConsolidado(c.Planilha, c.Regras())
		if err != nil {
			erroJSON(w, http.StatusInternalServerError, err.Error())
			return
		}
		marcarPastas(res, Varrer(c.Raiz))
		escreverJSON(w, http.StatusOK, res)
	})
	// Aba inteira, para ver e editar a planilha dentro do app.
	mux.HandleFunc("GET /api/aba", func(w http.ResponseWriter, r *http.Request) {
		c := lerConfig()
		res, err := LerAba(c.Planilha, r.URL.Query().Get("modal"), c.Regras())
		if err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, res)
	})
	mux.HandleFunc("POST /api/celula", func(w http.ResponseWriter, r *http.Request) {
		var body EditaCelula
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		mu.Lock() // não pode brigar com uma consolidação em andamento
		err := EditarCelula(lerConfig().Planilha, body, lerConfig().Regras())
		mu.Unlock()
		if err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		escreverJSON(w, http.StatusOK, map[string]bool{"ok": true})
	})
	mux.HandleFunc("POST /api/rodar", func(w http.ResponseWriter, r *http.Request) {
		var body pedidoRodar
		if err := json.NewDecoder(r.Body).Decode(&body); err != nil {
			erroJSON(w, http.StatusBadRequest, err.Error())
			return
		}
		e, err := rodar(body)
		if err != nil {
			erroJSON(w, http.StatusInternalServerError, err.Error())
			return
		}
		// A tela espera os campos do resultado no mesmo nível de id/quando/texto.
		saida := map[string]any{}
		b, _ := json.Marshal(e.Resultado)
		_ = json.Unmarshal(b, &saida)
		saida["id"], saida["quando"], saida["texto"] = e.ID, e.Quando, e.Texto
		escreverJSON(w, http.StatusOK, saida)
	})
	mux.HandleFunc("GET /api/log/{id}", func(w http.ResponseWriter, r *http.Request) {
		id := r.PathValue("id")
		for _, h := range historico {
			if h.ID == id {
				escreverJSON(w, http.StatusOK, h)
				return
			}
		}
		erroJSON(w, http.StatusNotFound, "execução não encontrada")
	})

	// A tela é servida só para quem está na própria máquina.
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if h, _, err := net.SplitHostPort(r.RemoteAddr); err != nil || (h != "127.0.0.1" && h != "::1") {
			http.Error(w, "forbidden", http.StatusForbidden)
			return
		}
		mux.ServeHTTP(w, r)
	})
}

// open abre a tela numa janela própria, sem barra de endereço e sem abas, para
// parecer aplicativo e não site. Mesma ordem de busca do mqtt-panel: numa
// máquina sem admin o Edge e o Chrome ficam em LocalAppData.
func open(url string) {
	if runtime.GOOS != "windows" {
		_ = exec.Command("xdg-open", url).Start()
		return
	}
	for _, dir := range []string{os.Getenv("ProgramFiles(x86)"), os.Getenv("ProgramFiles"), os.Getenv("LocalAppData")} {
		if dir == "" {
			continue
		}
		for _, exe := range []string{`Microsoft\Edge\Application\msedge.exe`, `Google\Chrome\Application\chrome.exe`} {
			p := filepath.Join(dir, exe)
			if _, err := os.Stat(p); err != nil {
				continue
			}
			perfil := filepath.Join(os.Getenv("LocalAppData"), "FatorImportacao", "janela")
			cmd := exec.Command(p, "--app="+url, "--window-size=1180,920",
				"--user-data-dir="+perfil, "--no-first-run", "--no-default-browser-check")
			if cmd.Start() == nil {
				// Sem cmd.Wait() aqui: o Edge costuma repassar a janela para um
				// processo já existente e sair em seguida, e encerrar o app nessa
				// hora deixava a janela aberta contra um servidor morto.
				return
			}
		}
	}
	_ = exec.Command("rundll32", "url.dll,FileProtocolHandler", url).Start()
}

// nossaInstancia diz se quem está na porta é outra cópia deste app, e não um
// programa qualquer que pegou a porta antes.
func nossaInstancia(porta int) bool {
	c := http.Client{Timeout: 700 * time.Millisecond}
	r, err := c.Get(fmt.Sprintf("http://127.0.0.1:%d/api/vivo", porta))
	if err != nil {
		return false
	}
	defer r.Body.Close()
	return r.Header.Get("X-Fator-Importacao") == "1"
}

// escutar tenta a porta pedida e anda para a seguinte quando ela está ocupada
// por outro programa. Abrir a janela numa porta que ninguém serve era o que
// produzia a tela de "não foi possível acessar esta página".
func escutar(base int) (ln net.Listener, porta int, jaAberto bool) {
	for p := base; p < base+12; p++ {
		if l, err := net.Listen("tcp", fmt.Sprintf("127.0.0.1:%d", p)); err == nil {
			return l, p, false
		}
		if nossaInstancia(p) {
			return nil, p, true
		}
	}
	return nil, 0, false
}

// vigiarJanela encerra o app quando a janela some. A página dá sinal de vida a
// cada 20s; o Chrome afrouxa o timer de janela em segundo plano para um por
// minuto, daí a folga de 90s.
func vigiarJanela() {
	ultimoPing.Store(time.Now().Unix())
	for range time.Tick(15 * time.Second) {
		if time.Since(time.Unix(ultimoPing.Load(), 0)) > 90*time.Second {
			log.Printf("janela fechada, encerrando")
			os.Exit(0)
		}
	}
}

// Compilado com -H=windowsgui não existe console: sem arquivo de log, uma falha
// na subida não deixa rastro nenhum para o usuário.
func logParaArquivo() {
	if os.MkdirAll(filepath.Join(appDir, "logs"), 0o755) != nil {
		return
	}
	f, err := os.OpenFile(filepath.Join(appDir, "logs", "app.log"),
		os.O_CREATE|os.O_WRONLY|os.O_APPEND, 0o644)
	if err == nil {
		log.SetOutput(f)
	}
}

// lancar abre este programa de novo (já trocado pela versão nova), dizendo de qual versão veio; reaberto = a janela
// atual continua aberta e só recarrega, então ele não abre outra.
func lancar(exe string, reaberto bool) error {
	args := []string{"--atualizado=" + versao}
	if reaberto {
		args = append(args, "--reaberto")
	}
	for _, a := range os.Args[1:] {
		if !strings.HasPrefix(a, "--atualizado=") && a != "--reaberto" {
			args = append(args, a)
		}
	}
	cmd := exec.Command(exe, args...)
	cmd.Dir = filepath.Dir(exe)
	return cmd.Start()
}

// reiniciarNaVersaoNova troca o programa pela atualização já baixada e abre a nova cópia. Nunca no meio de uma
// consolidação ou de uma edição na planilha: o `mu` fica preso e o programa fecha logo depois.
func reiniciarNaVersaoNova() error {
	if atualizador == nil || !atualizador.foto().Pronta {
		return errors.New("não há atualização baixada para aplicar")
	}
	exe, err := os.Executable()
	if err != nil {
		return err
	}
	if !mu.TryLock() {
		return errors.New("há uma consolidação ou edição em andamento; espere terminar e reinicie de novo")
	}
	ok, err := trocar(exe)
	if err != nil || !ok {
		mu.Unlock()
		if err == nil {
			err = errors.New("a versão baixada não está mais na pasta")
		}
		return fmt.Errorf("não foi possível trocar o programa pela versão nova: %v. Ela entra na próxima vez que o app abrir", err)
	}
	reiniciando.Store(true)
	go func() {
		time.Sleep(400 * time.Millisecond) // deixa a resposta chegar à janela
		if ouvinte != nil {
			ouvinte.Close()
		}
		if err := lancar(exe, true); err != nil {
			log.Printf("não abriu a versão nova: %v", err)
		}
		os.Exit(0)
	}()
	return nil
}

func main() {
	reaberto := flag.Bool("reaberto", false, "após atualização: não abre outra janela (uso interno)")
	flag.String("atualizado", "", "versão de onde veio esta abertura (uso interno)")
	porta := flag.Int("porta", 7317, "porta do servidor local")
	semJanela := flag.Bool("sem-janela", false, "não abrir a janela (usado em teste)")
	flag.StringVar(&raizFlag, "raiz", "", "pasta de dados, sobrepõe a configuração")
	cfg := flag.String("config", "", "caminho do config.json")
	flag.Parse()

	// Rodando como .exe portátil a config fica ao lado dele; por `go run`, no cwd.
	if exe, err := os.Executable(); err == nil && !strings.Contains(exe, "go-build") {
		appDir = filepath.Dir(exe)
	} else {
		appDir, _ = os.Getwd()
	}
	configPath = *cfg
	if configPath == "" {
		configPath = filepath.Join(appDir, "config.json")
	}

	logParaArquivo()
	carregarHistorico()

	// Atualização baixada da última vez entra agora, antes de subir o servidor; só no .exe publicado.
	if exe, err := os.Executable(); err == nil && !strings.Contains(exe, "go-build") {
		limparSobras(appDir)
		if ok, err := trocar(exe); ok {
			if err := lancar(exe, false); err == nil {
				return
			}
		} else if err != nil {
			log.Printf("atualização não aplicada: %v", err)
		}
		atualizador = novoAtualizador(appDir, baseAtualizacao, baixadorPadrao)
		for _, a := range os.Args[1:] {
			if v, ok := strings.CutPrefix(a, "--atualizado="); ok {
				atualizador.estado.Anterior = v
			}
		}
	}

	ln, p, jaAberto := escutar(*porta)
	url := fmt.Sprintf("http://127.0.0.1:%d/", p)
	if jaAberto {
		// Segunda execução não sobe outro servidor: traz a janela da que já está aberta.
		log.Printf("o app já está aberto em %s; trazendo a janela", url)
		if !*semJanela {
			open(url)
		}
		return
	}
	if ln == nil {
		log.Printf("nenhuma porta livre entre %d e %d", *porta, *porta+11)
		return
	}

	ouvinte = ln
	log.Printf("Fator de importação %s em %s (configuração: %s)", versao, url, configPath)
	if atualizador != nil {
		atualizador.vigiar()
	}
	if !*semJanela {
		if !*reaberto {
			open(url)
		}
		go vigiarJanela()
	}
	err := http.Serve(ln, handler())
	if reiniciando.Load() {
		select {} // o listener foi solto de propósito; quem encerra é a rotina de reinício
	}
	log.Fatal(err)
}

// marcarPastas põe em cada pedido o mês da pasta de onde ele veio. Pedido que não está mais em dados\ fica sem.
// shortcut: o nome da pasta não tem ano, então "Novembro" de dois anos cai no mesmo grupo; incluir o ano no nome da pasta resolve.
func marcarPastas(c *Consolidado, alvos []Alvo) {
	pasta := map[string]string{}
	for _, a := range alvos {
		pasta[a.Modal+"|"+a.NRef] = a.Mes
	}
	for i := range c.Pedidos {
		c.Pedidos[i].Pasta = pasta[c.Pedidos[i].Modal+"|"+c.Pedidos[i].NRef]
	}
}

var nomesMeses = []string{"janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"}
var (
	reAnoMes = regexp.MustCompile(`^(\d{4})-(\d{2})`)
	reAno    = regexp.MustCompile(`\b(20\d{2})\b`)
)

// periodoDaPasta transforma o nome da pasta do mês em "AAAA-MM" para ordenar, e diz o ano quando o nome não traz.
// shortcut: sem ano no nome, assume a ocorrência mais recente do mês até hoje; pasta com mais de 12 meses
// sai com o ano errado. Para fixar, ponha o ano no nome da pasta (ex.: "Novembro 2025").
func periodoDaPasta(nome string, hoje time.Time) (chave, ano string) {
	if m := reAnoMes.FindStringSubmatch(nome); m != nil {
		return m[1] + "-" + m[2], ""
	}
	n := strings.NewReplacer("ç", "c", "Ç", "c").Replace(strings.ToLower(nome))
	for i, nm := range nomesMeses {
		if !strings.Contains(n, nm) {
			continue
		}
		mes := i + 1
		if m := reAno.FindStringSubmatch(nome); m != nil {
			return fmt.Sprintf("%s-%02d", m[1], mes), ""
		}
		y := hoje.Year()
		if mes > int(hoje.Month()) {
			y--
		}
		return fmt.Sprintf("%d-%02d", y, mes), strconv.Itoa(y)
	}
	return "", ""
}
