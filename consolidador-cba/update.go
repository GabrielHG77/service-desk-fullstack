package main

// Self-update: the app keeps itself current in the folder it runs from, wherever that is. On start it reads
// dist/version.txt from the branch (the version and the SHA-256 of the .exe), downloads a newer .exe next to itself
// as ConsolidadorCBA.atualizacao.exe, checks it, and swaps it in: right away when the person clicks Reiniciar agora,
// else on the next start. Before this, an update only reached the copy the install command knew about.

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

// updateBase is where the published .exe and its version.txt live (the raw files of the branch, as the install
// command downloads them).
const updateBase = "https://github.com/GabrielHG77/service-desk-fullstack/raw/refs/heads/claude/understand-query-code-yv85xs/consolidador-cba/dist/"

const (
	pendingExe  = "ConsolidadorCBA.atualizacao.exe" // a checked download waiting to be swapped in
	pendingInfo = "ConsolidadorCBA.atualizacao.txt" // its version, so a stale one is never swapped in
	oldExe      = "ConsolidadorCBA.antigo.exe"      // the program renamed out of the way while it still runs
)

// newerVersion says whether version a is after b ("1.10.0" after "1.9.3"); anything unreadable is not newer.
func newerVersion(a, b string) bool {
	pa, pb := versionParts(a), versionParts(b)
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

func versionParts(v string) []int {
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

// releaseInfo is dist/version.txt: the version on the first line, the .exe's SHA-256 (hex) on the second.
type releaseInfo struct {
	Version string
	SHA256  string
}

func parseRelease(data []byte) (releaseInfo, error) {
	var lines []string
	sc := bufio.NewScanner(bytes.NewReader(data))
	for sc.Scan() {
		if t := strings.TrimSpace(sc.Text()); t != "" {
			lines = append(lines, t)
		}
	}
	if len(lines) < 2 || versionParts(lines[0]) == nil || len(lines[1]) != 64 {
		return releaseInfo{}, errors.New("version.txt em formato inesperado")
	}
	if _, err := hex.DecodeString(lines[1]); err != nil {
		return releaseInfo{}, errors.New("version.txt em formato inesperado")
	}
	return releaseInfo{Version: lines[0], SHA256: strings.ToLower(lines[1])}, nil
}

// fetcher downloads url to w; the Windows build falls back to curl.exe when Go's own request cannot get through.
type fetcher func(ctx context.Context, url string, w io.Writer) error

func httpFetch(ctx context.Context, url string, w io.Writer) error {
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

// updateState is what the window shows about updates.
type updateState struct {
	Current  string `json:"current"`
	Latest   string `json:"latest,omitempty"`
	Ready    bool   `json:"ready"`              // downloaded and checked: Reiniciar agora swaps it in
	Busy     bool   `json:"busy"`               // checking or downloading
	Previous string `json:"previous,omitempty"` // this start came right after an update from this version
	Error    string `json:"error,omitempty"`
	Disabled bool   `json:"disabled,omitempty"`
}

type updater struct {
	dir   string // the folder of the running program
	base  string
	fetch fetcher

	mu    sync.Mutex
	state updateState
}

func newUpdater(dir, base string, fetch fetcher) *updater {
	return &updater{dir: dir, base: base, fetch: fetch, state: updateState{Current: version}}
}

func (u *updater) snapshot() updateState {
	u.mu.Lock()
	defer u.mu.Unlock()
	return u.state
}

func (u *updater) set(f func(*updateState)) {
	u.mu.Lock()
	f(&u.state)
	u.mu.Unlock()
}

// check looks for a newer version and, if there is one, downloads and checks it next to the program.
func (u *updater) check(ctx context.Context) {
	u.set(func(s *updateState) { s.Busy, s.Error = true, "" })
	err := u.download(ctx)
	u.set(func(s *updateState) {
		s.Busy = false
		if err != nil {
			s.Error = err.Error()
		}
	})
}

func (u *updater) download(ctx context.Context) error {
	var buf bytes.Buffer
	if err := u.fetch(ctx, u.base+"version.txt", &buf); err != nil {
		return fmt.Errorf("não foi possível ver se há versão nova: %w", err)
	}
	rel, err := parseRelease(buf.Bytes())
	if err != nil {
		return err
	}
	u.set(func(s *updateState) { s.Latest = rel.Version })
	if !newerVersion(rel.Version, version) {
		return nil
	}
	if v, _ := os.ReadFile(filepath.Join(u.dir, pendingInfo)); strings.TrimSpace(string(v)) == rel.Version {
		if sum, err := fileSHA256(filepath.Join(u.dir, pendingExe)); err == nil && sum == rel.SHA256 {
			u.set(func(s *updateState) { s.Ready = true })
			return nil
		}
	}
	tmp := filepath.Join(u.dir, pendingExe+".baixando")
	f, err := os.Create(tmp)
	if err != nil {
		return fmt.Errorf("não foi possível gravar a versão nova na pasta do programa: %w", err)
	}
	h := sha256.New()
	err = u.fetch(ctx, u.base+"ConsolidadorCBA.exe", io.MultiWriter(f, h))
	if cerr := f.Close(); err == nil {
		err = cerr
	}
	if err == nil && hex.EncodeToString(h.Sum(nil)) != rel.SHA256 {
		err = errors.New("o arquivo baixado não confere com o publicado (talvez a publicação ainda esteja chegando); tento de novo na próxima vez")
	}
	if err == nil && !isWindowsExe(tmp) {
		err = errors.New("o arquivo baixado não é um programa do Windows")
	}
	if err != nil {
		os.Remove(tmp)
		return err
	}
	os.Remove(filepath.Join(u.dir, pendingExe))
	if err := os.Rename(tmp, filepath.Join(u.dir, pendingExe)); err != nil {
		os.Remove(tmp)
		return err
	}
	if err := os.WriteFile(filepath.Join(u.dir, pendingInfo), []byte(rel.Version+"\n"), 0o644); err != nil {
		return err
	}
	u.set(func(s *updateState) { s.Ready = true })
	return nil
}

func fileSHA256(p string) (string, error) {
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

func isWindowsExe(p string) bool {
	f, err := os.Open(p)
	if err != nil {
		return false
	}
	defer f.Close()
	head := make([]byte, 2)
	_, err = io.ReadFull(f, head)
	return err == nil && string(head) == "MZ"
}

// swapIn puts a waiting update in the place of the program at exe: the program is renamed to ConsolidadorCBA.antigo.exe
// (Windows lets a running program be renamed, not deleted) and the update takes its name. It returns false, with
// everything as it was, when there is no update for a newer version or a rename fails.
func swapIn(exe string) (bool, error) {
	dir := filepath.Dir(exe)
	next := filepath.Join(dir, pendingExe)
	v, err := os.ReadFile(filepath.Join(dir, pendingInfo))
	if err != nil {
		return false, nil
	}
	if _, err := os.Stat(next); err != nil || !newerVersion(strings.TrimSpace(string(v)), version) {
		// A leftover for this version or an older one: nothing to swap in.
		os.Remove(next)
		os.Remove(filepath.Join(dir, pendingInfo))
		return false, nil
	}
	old := filepath.Join(dir, oldExe)
	os.Remove(old)
	if err := os.Rename(exe, old); err != nil {
		return false, err
	}
	if err := os.Rename(next, exe); err != nil {
		os.Rename(old, exe)
		return false, err
	}
	os.Remove(filepath.Join(dir, pendingInfo))
	return true, nil
}

// startChecking checks now and every six hours while the app is open, unless updates are turned off.
func (u *updater) startChecking(enabled func() bool) {
	go func() {
		for {
			if enabled() {
				ctx, cancel := context.WithTimeout(context.Background(), 5*time.Minute)
				u.check(ctx)
				cancel()
			} else {
				u.set(func(s *updateState) { s.Disabled = true })
			}
			time.Sleep(6 * time.Hour)
		}
	}()
}
