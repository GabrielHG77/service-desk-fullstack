// Consolidador CBA: a window showing the screen in ui/, plus what a page cannot do by itself: remember the folder,
// read its Excel files from disk, and save the result where the user picks with the Windows dialogs.
// The screen talks to this program over 127.0.0.1, guarded by the Host header and a token only the page knows.
package main

import (
	"bytes"
	"crypto/rand"
	"crypto/subtle"
	"embed"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"net/http"
	"os"
	"path/filepath"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"syscall"
	"time"
)

//go:embed ui
var uiFS embed.FS

// Config is what the app remembers between runs, in %APPDATA%\ConsolidadorCBA\config.json.
type Config struct {
	Folder    string `json:"folder"`
	BoqFolder string `json:"boqFolder"` // the folder with the Sales BoQ lists (the BoQ tab)
	Kind      string `json:"kind"`      // the tab open last: "sap" or "boq"
	ExportDir string `json:"exportDir"`
	Sheet     string `json:"sheet"`
	Decimal   string `json:"decimal"`
	// Every column the files of a tab bring goes to the spreadsheet: Columns is the order the person set for the SAP
	// files (the others come after, as they come) and Hidden the ones unticked; BoqColumns and BoqHidden the same for
	// the BoQ lists. The two tabs share nothing.
	Columns    []string `json:"columns"`
	Hidden     []string `json:"hidden"`
	BoqColumns []string `json:"boqColumns"`
	BoqHidden  []string `json:"boqHidden"`
	// The sheet to read of each file (by its path in the folder) and the rules that pick one (sheetpick.go), of each tab.
	SheetPicks    map[string]string `json:"sheetPicks,omitempty"`
	SheetRules    []SheetRule       `json:"sheetRules,omitempty"`
	BoqSheetPicks map[string]string `json:"boqSheetPicks,omitempty"`
	BoqSheetRules []SheetRule       `json:"boqSheetRules,omitempty"`
	// The columns added by picking their first cell in a sheet (addcol.go), of each tab.
	Added    []AddedCol `json:"added,omitempty"`
	BoqAdded []AddedCol `json:"boqAdded,omitempty"`
	Repeated string     `json:"repeated"`
	Planilha string     `json:"planilha"` // the consolidated spreadsheet of the SAP files
	// The BoQ lists' own spreadsheet: never the same file as the SAP one.
	BoqPlanilha string `json:"boqPlanilha"`
	Backup      *bool  `json:"backup"`     // copy the spreadsheet to .bak.xlsx before writing; nil = yes
	Theme       string `json:"theme"`      // "auto" (follows Windows), "light" or "dark"
	AutoUpdate  *bool  `json:"autoUpdate"` // keep the program up to date by itself (update.go); nil = yes
	// What each chart of the dashboard shows when the person picked another column or chart type (dash.js): Visuals
	// for the SAP files, BoqVisuals for the BoQ lists.
	Visuals    map[string]VisualPick `json:"visuals,omitempty"`
	BoqVisuals map[string]VisualPick `json:"boqVisuals,omitempty"`
}

// VisualPick is the column, chart type and "(Em branco)" a person chose for one chart of the dashboard.
type VisualPick struct {
	Col   string `json:"col,omitempty"`
	Type  string `json:"type,omitempty"`
	Blank bool   `json:"blank,omitempty"`
	// The Length chart: divide the sum by 1000 (a column in mm shown in meters); nil = the default of the tab.
	Div1000 *bool `json:"div1000,omitempty"`
}

// theme is the page's data-theme, set when the page is served so a chosen theme shows from the first paint.
func (c Config) theme() string {
	if c.Theme == "light" || c.Theme == "dark" {
		return c.Theme
	}
	return "auto"
}

// planilhaOf is the spreadsheet a tab ("sap" or "boq") writes to. Each tab has its own: a BoQ spreadsheet that is the
// SAP one (both together, up to 1.14) is not used, and the screen asks for another.
func (c Config) planilhaOf(kind string) string {
	if kind != "boq" {
		return c.Planilha
	}
	return c.BoqPlanilha
}

func samePlanilha(a, b string) bool {
	return a != "" && b != "" && strings.EqualFold(filepath.Clean(a), filepath.Clean(b))
}

func kindOf(r *http.Request) string {
	if r.URL.Query().Get("kind") == "boq" {
		return "boq"
	}
	return "sap"
}

// updatesOn says whether the program updates itself.
func (c Config) updatesOn() bool { return c.AutoUpdate == nil || *c.AutoUpdate }

// keepsBackup says whether to copy the spreadsheet to .bak.xlsx before writing: the request's choice, else the saved one.
func (c Config) keepsBackup(asked *bool) bool {
	if asked != nil {
		return *asked
	}
	return c.Backup == nil || *c.Backup
}

type fileInfo struct {
	ID       string `json:"id"`
	Rel      string `json:"rel"`
	Name     string `json:"name"`
	Size     int64  `json:"size"`
	Modified int64  `json:"modified"`
	Temp     bool   `json:"temp"`
}

type scanResult struct {
	Folder    string     `json:"folder"`
	Files     []fileInfo `json:"files"`
	Other     int        `json:"other"`
	Truncated bool       `json:"truncated"`
}

// desktop is what only the operating system can do: its dialogs and opening files in their programs.
type desktop interface {
	pickFolder(start string) (string, error)
	saveFile(title, name, dir, kind string, overwrite bool) (string, error)
	open(path string) error
	reveal(path string) error
}

var errCancelled = errors.New("cancelled")

const version = "1.18.1"

// command is what the arguments ask for instead of opening the window: "instalar", "desinstalar" or "".
func command(args []string) string {
	for _, a := range args {
		switch strings.ToLower(strings.TrimLeft(a, "-/")) {
		case "instalar", "install":
			return "instalar"
		case "desinstalar", "uninstall":
			return "desinstalar"
		}
	}
	return ""
}

// maxEntries stops a scan of a whole drive picked by mistake.
const maxEntries = 50000

// scanFolder lists the .xlsx and .xlsm files under root, subfolders included, like Folder.Files in the query.
// The paths in ignore (the consolidated spreadsheet and its copy, when they live in the folder) are left out.
func scanFolder(root string, ignore ...string) (scanResult, map[string]string, error) {
	res := scanResult{Folder: root, Files: []fileInfo{}}
	info, err := os.Stat(root)
	if err != nil {
		return res, nil, err
	}
	if !info.IsDir() {
		return res, nil, fmt.Errorf("%s não é uma pasta", root)
	}
	paths := map[string]string{}
	seen := 0
	errStop := errors.New("stop")
	err = filepath.WalkDir(root, func(p string, d fs.DirEntry, err error) error {
		if err != nil {
			if p == root {
				return err
			}
			if d != nil && d.IsDir() {
				return fs.SkipDir // a subfolder without permission does not stop the rest
			}
			return nil
		}
		if seen++; seen > maxEntries {
			res.Truncated = true
			return errStop
		}
		if d.IsDir() {
			return nil
		}
		if strings.HasPrefix(d.Name(), "~cba-gravando-") {
			return nil
		}
		for _, skip := range ignore {
			if skip != "" && strings.EqualFold(filepath.Clean(skip), filepath.Clean(p)) {
				return nil
			}
		}
		ext := strings.ToLower(filepath.Ext(d.Name()))
		if ext != ".xlsx" && ext != ".xlsm" {
			res.Other++
			return nil
		}
		fi, err := d.Info()
		if err != nil {
			return nil
		}
		rel, _ := filepath.Rel(root, p)
		id := "f" + strconv.Itoa(len(res.Files)+1)
		res.Files = append(res.Files, fileInfo{
			ID: id, Rel: filepath.ToSlash(rel), Name: d.Name(), Size: fi.Size(),
			Modified: fi.ModTime().UnixMilli(), Temp: strings.HasPrefix(d.Name(), "~$"),
		})
		paths[id] = p
		return nil
	})
	if err != nil && err != errStop {
		return res, nil, err
	}
	sort.SliceStable(res.Files, func(i, j int) bool {
		return strings.ToLower(res.Files[i].Rel) < strings.ToLower(res.Files[j].Rel)
	})
	return res, paths, nil
}

type app struct {
	token   string
	host    string // "127.0.0.1:port", the only Host the page is served under (blocks DNS rebinding)
	cfgPath string
	desk    desktop
	pinged  atomic.Int64 // unix ms of the last sign of life from the page

	mu       sync.Mutex
	cfg      Config
	files    map[string]string // id -> path, from the last scan
	exported map[string]bool   // files this app saved: the only ones it opens or shows in Explorer
	writing  sync.Mutex        // one write to the spreadsheet at a time

	updates *updater     // the self-update (update.go); its state is shown by the window
	restart func() error // swaps a downloaded update in and opens it (Windows only; nil elsewhere)
}

func (a *app) allow(path string) {
	a.mu.Lock()
	a.exported[path] = true
	a.mu.Unlock()
}

// answerPlanilha tells the screen which items the spreadsheet already has; a spreadsheet that cannot be read
// comes back with its error, so the screen can say what is wrong with it.
func (a *app) answerPlanilha(w http.ResponseWriter, kind string) {
	c := a.config()
	path := c.planilhaOf(kind)
	if path == "" {
		writeJSON(w, http.StatusOK, planilhaInfo{Keys: map[string]string{}})
		return
	}
	if kind == "boq" && samePlanilha(path, c.Planilha) {
		writeJSON(w, http.StatusOK, map[string]any{"path": path, "exists": true, "keys": map[string]string{},
			"error": "Esta planilha é a mesma dos arquivos do SAP. Agora cada aba tem a sua planilha: escolha outra para as listas BoQ."})
		return
	}
	info, err := readPlanilha(path)
	if err != nil {
		writeJSON(w, http.StatusOK, map[string]any{"path": path, "exists": info.Exists, "keys": map[string]string{}, "error": err.Error()})
		return
	}
	a.allow(path)
	writeJSON(w, http.StatusOK, info)
}

func planilhaFailure(err error) string {
	if sharingViolation(err) {
		return "A planilha está aberta no Excel. Feche-a e grave de novo."
	}
	if errors.Is(err, fs.ErrPermission) {
		return "Sem permissão para gravar na planilha (ela pode estar aberta no Excel)."
	}
	return "Não foi possível gravar na planilha: " + err.Error()
}

func newApp(host, cfgPath string, desk desktop) *app {
	b := make([]byte, 16)
	rand.Read(b)
	a := &app{token: hex.EncodeToString(b), host: host, cfgPath: cfgPath, desk: desk, files: map[string]string{}, exported: map[string]bool{},
		updates: newUpdater("", updateBase, httpFetch)}
	a.updates.state.Disabled = true // until the Windows program starts checking
	if data, err := os.ReadFile(cfgPath); err == nil {
		json.Unmarshal(data, &a.cfg)
	}
	a.pinged.Store(time.Now().UnixMilli())
	return a
}

func defaultConfigPath() string {
	dir, err := os.UserConfigDir()
	if err != nil {
		dir = os.TempDir()
	}
	return filepath.Join(dir, "ConsolidadorCBA", "config.json")
}

func (a *app) saveConfig(c Config) error {
	a.mu.Lock()
	a.cfg = c
	a.mu.Unlock()
	data, _ := json.MarshalIndent(c, "", "  ")
	if err := os.MkdirAll(filepath.Dir(a.cfgPath), 0o755); err != nil {
		return err
	}
	tmp := a.cfgPath + ".tmp"
	if err := os.WriteFile(tmp, data, 0o644); err != nil {
		return err
	}
	return os.Rename(tmp, a.cfgPath)
}

func (a *app) config() Config {
	a.mu.Lock()
	defer a.mu.Unlock()
	return a.cfg
}

const csp = "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; object-src 'none'; base-uri 'none'; form-action 'none'"

var staticTypes = map[string]string{
	"app.js": "text/javascript; charset=utf-8", "core.js": "text/javascript; charset=utf-8", "dash.js": "text/javascript; charset=utf-8",
	"xlsx.full.min.js": "text/javascript; charset=utf-8", "style.css": "text/css; charset=utf-8", "icon.png": "image/png",
	"inter.woff2": "font/woff2", "space-grotesk.woff2": "font/woff2",
	"jspdf.umd.min.js": "text/javascript; charset=utf-8", "jspdf.autotable.min.js": "text/javascript; charset=utf-8",
	"pdf.js": "text/javascript; charset=utf-8",
}

func (a *app) handler() http.Handler {
	mux := http.NewServeMux()
	index, _ := uiFS.ReadFile("ui/index.html")
	page := bytes.Replace(index, []byte("{{TOKEN}}"), []byte(a.token), 1)
	page = bytes.ReplaceAll(page, []byte("{{VERSION}}"), []byte(strings.TrimSuffix(version, ".0")))
	mux.HandleFunc("GET /{$}", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "text/html; charset=utf-8")
		w.Header().Set("Content-Security-Policy", csp)
		w.Header().Set("Cache-Control", "no-store")
		w.Write(bytes.Replace(page, []byte("{{THEME}}"), []byte(a.config().theme()), 1))
	})
	mux.HandleFunc("GET /ui/{name}", func(w http.ResponseWriter, r *http.Request) {
		name := r.PathValue("name")
		typ, ok := staticTypes[name]
		if !ok {
			http.NotFound(w, r)
			return
		}
		body, _ := uiFS.ReadFile("ui/" + name)
		w.Header().Set("Content-Type", typ)
		w.Header().Set("Cache-Control", "no-store")
		w.Write(body)
	})

	mux.HandleFunc("GET /api/config", func(w http.ResponseWriter, r *http.Request) {
		writeJSON(w, http.StatusOK, a.config())
	})
	mux.HandleFunc("PUT /api/config", func(w http.ResponseWriter, r *http.Request) {
		var c Config
		if err := json.NewDecoder(io.LimitReader(r.Body, 1<<20)).Decode(&c); err != nil {
			writeError(w, http.StatusBadRequest, "Configuração inválida.")
			return
		}
		old := a.config()
		// These change only through the dialogs and the scan.
		c.Folder, c.BoqFolder, c.ExportDir, c.Planilha = old.Folder, old.BoqFolder, old.ExportDir, old.Planilha
		c.BoqPlanilha = old.BoqPlanilha
		if err := a.saveConfig(c); err != nil {
			writeError(w, http.StatusInternalServerError, "Não foi possível guardar os ajustes: "+err.Error())
			return
		}
		writeJSON(w, http.StatusOK, c)
	})
	mux.HandleFunc("POST /api/pick-folder", func(w http.ResponseWriter, r *http.Request) {
		start := a.config().Folder
		if r.URL.Query().Get("kind") == "boq" && a.config().BoqFolder != "" {
			start = a.config().BoqFolder
		}
		p, err := a.desk.pickFolder(start)
		if errors.Is(err, errCancelled) {
			writeJSON(w, http.StatusOK, map[string]any{"cancelled": true})
			return
		}
		if err != nil {
			writeError(w, http.StatusInternalServerError, "Não foi possível abrir a janela de pastas: "+err.Error())
			return
		}
		writeJSON(w, http.StatusOK, map[string]any{"path": p})
	})
	mux.HandleFunc("GET /api/scan", func(w http.ResponseWriter, r *http.Request) {
		root := r.URL.Query().Get("path")
		boq := r.URL.Query().Get("kind") == "boq"
		if root == "" {
			root = a.config().Folder
			if boq {
				root = a.config().BoqFolder
			}
		}
		if root == "" {
			writeError(w, http.StatusNotFound, "Nenhuma pasta escolhida.")
			return
		}
		pl := a.config().planilhaOf(r.URL.Query().Get("kind"))
		res, paths, err := scanFolder(root, pl, backupPath(pl))
		if err != nil {
			msg := "Não foi possível ler a pasta " + root + "."
			if errors.Is(err, fs.ErrNotExist) {
				msg = "A pasta " + root + " não foi encontrada. Se ela fica no drive Y:, confira se ele está conectado."
			} else if errors.Is(err, fs.ErrPermission) {
				msg = "Sem permissão para ler a pasta " + root + "."
			}
			writeError(w, http.StatusNotFound, msg)
			return
		}
		a.mu.Lock()
		a.files = paths
		a.mu.Unlock()
		c := a.config()
		if boq {
			c.BoqFolder = root
		} else {
			c.Folder = root
		}
		a.saveConfig(c)
		writeJSON(w, http.StatusOK, res)
	})
	mux.HandleFunc("GET /api/sheet", func(w http.ResponseWriter, r *http.Request) {
		a.mu.Lock()
		p, ok := a.files[r.URL.Query().Get("id")]
		a.mu.Unlock()
		if !ok {
			writeError(w, http.StatusNotFound, "Arquivo fora da última leitura da pasta.")
			return
		}
		sheet := r.URL.Query().Get("sheet")
		if sheet == "" {
			sheet = "Data"
		}
		t, err := readDataSheet(p, sheet, specOf(r.URL.Query().Get("pick"), r.URL.Query().Get("rules")))
		var problem fileProblem
		if errors.As(err, &problem) {
			// The file was read and has a problem: an answer for the window, not a failed request. With its sheets, for
			// the window to offer choosing one.
			writeJSON(w, http.StatusOK, map[string]any{"problem": string(problem), "sheets": sheetNamesOf(p)})
			return
		}
		if err != nil {
			writeError(w, http.StatusConflict, readFailure(err))
			return
		}
		w.Header().Set("Content-Type", "application/octet-stream")
		w.Header().Set("Cache-Control", "no-store")
		t.encode(w)
	})
	// Adicionar coluna (addcol.go): the first rows of a sheet of a file, to pick the cell, and the values of an added
	// column in a file.
	mux.HandleFunc("GET /api/celulas", func(w http.ResponseWriter, r *http.Request) {
		a.mu.Lock()
		p, ok := a.files[r.URL.Query().Get("id")]
		a.mu.Unlock()
		if !ok {
			writeError(w, http.StatusNotFound, "Arquivo fora da última leitura da pasta.")
			return
		}
		q := r.URL.Query()
		out, err := sheetPreview(p, kindOf(r), q.Get("sheet"), q.Get("main"))
		var problem fileProblem
		if errors.As(err, &problem) {
			writeJSON(w, http.StatusOK, map[string]string{"problem": string(problem)})
			return
		}
		if err != nil {
			writeError(w, http.StatusConflict, readFailure(err))
			return
		}
		writeJSON(w, http.StatusOK, out)
	})
	mux.HandleFunc("GET /api/coluna", func(w http.ResponseWriter, r *http.Request) {
		a.mu.Lock()
		p, ok := a.files[r.URL.Query().Get("id")]
		a.mu.Unlock()
		if !ok {
			writeError(w, http.StatusNotFound, "Arquivo fora da última leitura da pasta.")
			return
		}
		q := r.URL.Query()
		col, _ := strconv.Atoi(q.Get("col"))
		row, _ := strconv.Atoi(q.Get("row"))
		idx := -1
		if s := q.Get("idx"); s != "" {
			idx, _ = strconv.Atoi(s)
		}
		entries, found, err := columnValues(p, kindOf(r), q.Get("main"), AddedCol{Sheet: q.Get("sheet"), Col: col, Row: row, Index: idx})
		var problem fileProblem
		if errors.As(err, &problem) {
			writeJSON(w, http.StatusOK, map[string]string{"problem": string(problem)})
			return
		}
		if err != nil {
			writeError(w, http.StatusConflict, readFailure(err))
			return
		}
		writeJSON(w, http.StatusOK, map[string]any{"found": found, "entries": entries})
	})
	// A whole sheet, for the BoQ lists (grid.go).
	mux.HandleFunc("GET /api/grid", func(w http.ResponseWriter, r *http.Request) {
		a.mu.Lock()
		p, ok := a.files[r.URL.Query().Get("id")]
		a.mu.Unlock()
		if !ok {
			writeError(w, http.StatusNotFound, "Arquivo fora da última leitura da pasta.")
			return
		}
		g, err := readGrid(p, r.URL.Query().Get("sheet"), specOf(r.URL.Query().Get("pick"), r.URL.Query().Get("rules")))
		var problem fileProblem
		if errors.As(err, &problem) {
			writeJSON(w, http.StatusOK, map[string]any{"problem": string(problem), "sheets": sheetNamesOf(p)})
			return
		}
		if err != nil {
			writeError(w, http.StatusConflict, readFailure(err))
			return
		}
		writeJSON(w, http.StatusOK, g)
	})
	mux.HandleFunc("POST /api/export", func(w http.ResponseWriter, r *http.Request) {
		kind := r.URL.Query().Get("kind")
		name := filepath.Base(r.URL.Query().Get("name"))
		if kind != "xlsx" && kind != "csv" && kind != "pdf" || !strings.HasSuffix(strings.ToLower(name), "."+kind) {
			writeError(w, http.StatusBadRequest, "Tipo de arquivo inválido.")
			return
		}
		body, err := io.ReadAll(io.LimitReader(r.Body, 512<<20))
		if err != nil {
			writeError(w, http.StatusBadRequest, "O arquivo não chegou inteiro.")
			return
		}
		// The Excel copy comes as the table (export.go builds the file); the CSV and the PDF (ui/pdf.js) come ready.
		var table exportTable
		if kind == "xlsx" {
			if err := json.Unmarshal(body, &table); err != nil {
				writeError(w, http.StatusBadRequest, "A tabela não chegou inteira.")
				return
			}
		}
		c := a.config()
		dir := c.ExportDir
		if dir == "" {
			dir = c.Folder
		}
		title := "Salvar uma cópia do consolidado"
		if kind == "pdf" {
			title = "Salvar em PDF"
		}
		p, err := a.desk.saveFile(title, name, dir, kind, true)
		if errors.Is(err, errCancelled) {
			writeJSON(w, http.StatusOK, map[string]any{"cancelled": true})
			return
		}
		if err != nil {
			writeError(w, http.StatusInternalServerError, "Não foi possível abrir a janela de salvar: "+err.Error())
			return
		}
		if kind == "xlsx" {
			err = writeTableXlsx(p, table)
		} else {
			err = os.WriteFile(p, body, 0o644)
		}
		if err != nil {
			writeError(w, http.StatusConflict, writeFailure(err))
			return
		}
		a.mu.Lock()
		a.exported[p] = true
		a.mu.Unlock()
		c = a.config()
		c.ExportDir = filepath.Dir(p)
		a.saveConfig(c)
		writeJSON(w, http.StatusOK, map[string]any{"path": p})
	})
	for _, action := range []string{"open", "reveal"} {
		mux.HandleFunc("POST /api/"+action, func(w http.ResponseWriter, r *http.Request) {
			var req struct{ Path string }
			json.NewDecoder(io.LimitReader(r.Body, 1<<16)).Decode(&req)
			a.mu.Lock()
			ok := a.exported[req.Path]
			a.mu.Unlock()
			if !ok {
				writeError(w, http.StatusForbidden, "Só dá para abrir arquivos salvos por este app.")
				return
			}
			do := a.desk.open
			if action == "reveal" {
				do = a.desk.reveal
			}
			if err := do(req.Path); err != nil {
				writeError(w, http.StatusInternalServerError, "Não foi possível abrir: "+err.Error())
				return
			}
			writeJSON(w, http.StatusOK, map[string]any{})
		})
	}
	mux.HandleFunc("GET /api/planilha", func(w http.ResponseWriter, r *http.Request) {
		a.answerPlanilha(w, kindOf(r))
	})
	mux.HandleFunc("POST /api/planilha/escolher", func(w http.ResponseWriter, r *http.Request) {
		c := a.config()
		kind := kindOf(r)
		other := "boq"
		if kind == "boq" {
			other = "sap"
		}
		cur := c.planilhaOf(kind)
		name, dir := "Consolidado_CBA.xlsx", filepath.Dir(c.Folder) // beside DadosCBA, not inside it
		if kind == "boq" {
			name, dir = "Consolidado_BoQ.xlsx", filepath.Dir(c.BoqFolder)
		}
		if cur == "" {
			cur = c.planilhaOf(other)
			if cur != "" {
				dir = filepath.Dir(cur)
			}
		} else if !samePlanilha(cur, c.planilhaOf(other)) {
			dir, name = filepath.Dir(cur), filepath.Base(cur)
		}
		p, err := a.desk.saveFile("Escolha a planilha consolidada (uma que já existe ou um nome novo)", name, dir, "xlsx", false)
		if errors.Is(err, errCancelled) {
			writeJSON(w, http.StatusOK, map[string]any{"cancelled": true})
			return
		}
		if err != nil {
			writeError(w, http.StatusInternalServerError, "Não foi possível abrir a janela de escolher a planilha: "+err.Error())
			return
		}
		c = a.config()
		// Each tab writes to its own spreadsheet: never the other tab's.
		if samePlanilha(p, c.planilhaOf(other)) {
			which := "dos arquivos do SAP"
			if other == "boq" {
				which = "das listas BoQ"
			}
			writeError(w, http.StatusConflict, fmt.Sprintf("%s já é a planilha %s. Cada aba grava na sua planilha: escolha outro arquivo.", filepath.Base(p), which))
			return
		}
		if kind == "boq" {
			c.BoqPlanilha = p
		} else {
			c.Planilha = p
		}
		a.saveConfig(c)
		a.answerPlanilha(w, kind)
	})
	mux.HandleFunc("POST /api/planilha/gravar", func(w http.ResponseWriter, r *http.Request) {
		p := a.config().planilhaOf(kindOf(r))
		if p == "" {
			writeError(w, http.StatusBadRequest, "Escolha a planilha primeiro.")
			return
		}
		var req gravarReq
		if err := json.NewDecoder(io.LimitReader(r.Body, 512<<20)).Decode(&req); err != nil {
			writeError(w, http.StatusBadRequest, "Os dados não chegaram inteiros.")
			return
		}
		a.writing.Lock()
		res, err := writePlanilha(p, req, a.config().keepsBackup(req.Backup))
		a.writing.Unlock()
		if err != nil {
			writeError(w, http.StatusConflict, planilhaFailure(err))
			return
		}
		a.allow(p)
		writeJSON(w, http.StatusOK, res)
	})
	// Conferir sem gravar (dash.go): everything Gravar does, in memory; the spreadsheet is not touched.
	mux.HandleFunc("POST /api/planilha/conferir", func(w http.ResponseWriter, r *http.Request) {
		p := a.config().planilhaOf(kindOf(r))
		if p == "" {
			writeError(w, http.StatusBadRequest, "Escolha a planilha primeiro.")
			return
		}
		var req gravarReq
		if err := json.NewDecoder(io.LimitReader(r.Body, 512<<20)).Decode(&req); err != nil {
			writeError(w, http.StatusBadRequest, "Os dados não chegaram inteiros.")
			return
		}
		a.writing.Lock() // not halfway through a Gravar
		res, err := conferir(p, req)
		a.writing.Unlock()
		if err != nil {
			writeError(w, http.StatusConflict, readFailure(err))
			return
		}
		writeJSON(w, http.StatusOK, res)
	})
	// Excluir (excluir.go): a cell, a row or a column, in the source files and in the tab's spreadsheet. The window
	// sends the files by the ids the scan gave them.
	mux.HandleFunc("POST /api/excluir", func(w http.ResponseWriter, r *http.Request) {
		var req excluirReq
		if err := json.NewDecoder(io.LimitReader(r.Body, 16<<20)).Decode(&req); err != nil {
			writeError(w, http.StatusBadRequest, "Pedido inválido.")
			return
		}
		kind := kindOf(r)
		req.Kind = kind
		a.mu.Lock()
		resolve := func(id string) (string, bool) { p, ok := a.files[id]; return p, ok }
		ok := true
		for i := range req.Items {
			if req.Items[i].File, ok = resolve(req.Items[i].File); !ok {
				break
			}
		}
		for i := 0; ok && i < len(req.Files); i++ {
			req.Files[i], ok = resolve(req.Files[i])
		}
		sheets := map[string]string{}
		for id, s := range req.FileSheets {
			if p, found := resolve(id); found {
				sheets[p] = s
			}
		}
		req.FileSheets = sheets
		for j := 0; ok && j < len(req.Ops); j++ {
			op := &req.Ops[j]
			for i := 0; ok && i < len(op.Items); i++ {
				op.Items[i].File, ok = resolve(op.Items[i].File)
			}
			for i := 0; ok && i < len(op.Files); i++ {
				op.Files[i], ok = resolve(op.Files[i])
			}
		}
		a.mu.Unlock()
		if !ok {
			writeError(w, http.StatusConflict, "A pasta mudou desde a última leitura. Atualize (F5) e exclua de novo.")
			return
		}
		c := a.config()
		req.Planilha = c.planilhaOf(kind)
		keep := c.keepsBackup(req.Backup)
		req.Backup = &keep
		req.Copies = copiesDir(a.cfgPath)
		a.writing.Lock()
		res, err := excluir(req)
		a.writing.Unlock()
		if err != nil {
			writeError(w, http.StatusConflict, "Não foi possível excluir: "+err.Error())
			return
		}
		writeJSON(w, http.StatusOK, res)
	})
	// Painel: the dashboard's table from the spreadsheet as it is (dash.go).
	mux.HandleFunc("GET /api/planilha/painel", func(w http.ResponseWriter, r *http.Request) {
		p := a.config().planilhaOf(kindOf(r))
		if p == "" {
			writeError(w, http.StatusBadRequest, "Escolha a planilha primeiro.")
			return
		}
		a.writing.Lock()
		t, err := painel(p)
		a.writing.Unlock()
		if errors.Is(err, errNoPlanilha) {
			writeError(w, http.StatusConflict, err.Error())
			return
		}
		if err != nil {
			writeError(w, http.StatusConflict, readFailure(err))
			return
		}
		writeJSON(w, http.StatusOK, t)
	})
	mux.HandleFunc("POST /api/planilha/organizar", func(w http.ResponseWriter, r *http.Request) {
		p := a.config().planilhaOf(kindOf(r))
		if p == "" {
			writeError(w, http.StatusBadRequest, "Escolha a planilha primeiro.")
			return
		}
		var req organizarReq
		if err := json.NewDecoder(io.LimitReader(r.Body, 1<<20)).Decode(&req); err != nil {
			writeError(w, http.StatusBadRequest, "Pedido inválido.")
			return
		}
		a.writing.Lock()
		res, err := organizePlanilha(p, req, a.config().keepsBackup(req.Backup))
		a.writing.Unlock()
		if err != nil {
			writeError(w, http.StatusConflict, planilhaFailure(err))
			return
		}
		a.allow(p)
		writeJSON(w, http.StatusOK, res)
	})
	// The self-update (update.go): what there is, and Reiniciar agora.
	mux.HandleFunc("GET /api/update", func(w http.ResponseWriter, r *http.Request) {
		writeJSON(w, http.StatusOK, a.updates.snapshot())
	})
	mux.HandleFunc("POST /api/update/aplicar", func(w http.ResponseWriter, r *http.Request) {
		if a.restart == nil || !a.updates.snapshot().Ready {
			writeError(w, http.StatusConflict, "Não há atualização baixada para aplicar.")
			return
		}
		a.writing.Lock() // never in the middle of a write to the spreadsheet; the program closes right after
		if err := a.restart(); err != nil {
			a.writing.Unlock()
			writeError(w, http.StatusConflict, "Não foi possível trocar o programa pela versão nova: "+err.Error()+". Ela entra na próxima vez que o app abrir.")
			return
		}
		writeJSON(w, http.StatusOK, map[string]any{})
	})
	mux.HandleFunc("POST /api/ping", func(w http.ResponseWriter, r *http.Request) {
		a.pinged.Store(time.Now().UnixMilli())
		w.WriteHeader(http.StatusNoContent)
	})
	return a.guard(mux)
}

// guard serves only to the page this program opened: the right Host, and on /api/ the token written into it.
func (a *app) guard(next http.Handler) http.Handler {
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.Host != a.host {
			http.Error(w, "forbidden", http.StatusForbidden)
			return
		}
		if strings.HasPrefix(r.URL.Path, "/api/") && subtle.ConstantTimeCompare([]byte(r.Header.Get("X-Token")), []byte(a.token)) != 1 {
			http.Error(w, "forbidden", http.StatusForbidden)
			return
		}
		next.ServeHTTP(w, r)
	})
}

// waitForPage returns once the page has stopped saying it is open (used when it runs in an Edge window).
func (a *app) waitForPage(grace, quiet time.Duration) {
	start := time.Now()
	for {
		time.Sleep(2 * time.Second)
		last := time.UnixMilli(a.pinged.Load())
		if time.Since(start) > grace && time.Since(last) > quiet {
			return
		}
	}
}

// sharingViolation is ERROR_SHARING_VIOLATION: on Windows, the file is open in another program (usually Excel).
func sharingViolation(err error) bool {
	var errno syscall.Errno
	return runtime.GOOS == "windows" && errors.As(err, &errno) && errno == 32
}

func readFailure(err error) string {
	if sharingViolation(err) {
		return "O arquivo está bloqueado por outro programa."
	}
	return "Não foi possível ler o arquivo: " + err.Error()
}

func writeFailure(err error) string {
	if sharingViolation(err) {
		return "Não foi possível salvar: o arquivo está aberto no Excel. Feche-o e exporte de novo."
	}
	if errors.Is(err, fs.ErrPermission) {
		return "Não foi possível salvar: sem permissão para gravar nessa pasta."
	}
	return "Não foi possível salvar: " + err.Error()
}

func writeJSON(w http.ResponseWriter, status int, v any) {
	w.Header().Set("Content-Type", "application/json; charset=utf-8")
	w.Header().Set("Cache-Control", "no-store")
	w.WriteHeader(status)
	json.NewEncoder(w).Encode(v)
}

func writeError(w http.ResponseWriter, status int, msg string) {
	writeJSON(w, status, map[string]string{"error": msg})
}
