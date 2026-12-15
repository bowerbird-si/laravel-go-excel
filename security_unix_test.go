//go:build linux

package excel

import (
	"errors"
	"os"
	"path/filepath"
	"syscall"
	"testing"
	"time"
)

func TestRegularFileNoFollow(t *testing.T) {
	dir := t.TempDir()
	regular := filepath.Join(dir, "upload")
	if err := os.WriteFile(regular, []byte("H\nvalue\n"), 0600); err != nil {
		t.Fatal(err)
	}
	symlink := filepath.Join(dir, "link")
	if err := os.Symlink(regular, symlink); err != nil {
		t.Fatal(err)
	}
	r, err := OpenCSVFile(symlink)
	if err != nil {
		t.Fatal(err)
	}
	r.Close()
	for _, target := range []string{symlink, dir} {
		if _, err := OpenCSVFileNoFollow(target); !errors.Is(err, ErrNonRegularFile) {
			t.Fatal(err)
		}
		if _, err := OpenXLSXFileNoFollow(target); !errors.Is(err, ErrNonRegularFile) {
			t.Fatal(err)
		}
	}
	fifo := filepath.Join(dir, "fifo")
	if err := syscall.Mkfifo(fifo, 0600); err != nil {
		t.Fatal(err)
	}
	result := make(chan error, 1)
	go func() { _, err := OpenCSVFile(fifo); result <- err }()
	select {
	case err := <-result:
		if !errors.Is(err, ErrNonRegularFile) {
			t.Fatal(err)
		}
	case <-time.After(time.Second):
		t.Fatal("FIFO open blocked")
	}
	rows, err := New().ImportFileNoFollow(regular, "original.csv", "application/octet-stream")
	if err != nil || len(rows) != 1 || rows[0]["H"] != "value" {
		t.Fatalf("rows %#v, error %v", rows, err)
	}
	if _, err = New().ImportFileNoFollow(symlink, "original.csv", ""); !errors.Is(err, ErrNonRegularFile) {
		t.Fatal(err)
	}
}
