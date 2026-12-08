//go:build windows

package main

import (
	"bytes"
	"context"
	"fmt"
	"io"
	"os/exec"
	"syscall"
)

// baixarWin baixa com o Go e, se não passar (proxy que só o Windows conhece), com o curl.exe do Windows 10/11,
// o mesmo do comando de instalação.
func baixarWin(ctx context.Context, url string, w io.Writer) error {
	var buf bytes.Buffer
	err := baixarHTTP(ctx, url, &buf)
	if err == nil {
		_, err = io.Copy(w, &buf)
		return err
	}
	cmd := exec.CommandContext(ctx, "curl.exe", "-fsSL", "-H", "Cache-Control: no-cache", url)
	cmd.SysProcAttr = &syscall.SysProcAttr{HideWindow: true, CreationFlags: 0x08000000} // CREATE_NO_WINDOW
	cmd.Stdout = w
	if cerr := cmd.Run(); cerr != nil {
		return fmt.Errorf("%v (e pelo curl: %v)", err, cerr)
	}
	return nil
}

var baixadorPadrao baixador = baixarWin
