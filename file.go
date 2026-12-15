package excel

import (
	"fmt"
	"os"
)

func checkRegularPath(path string, noFollow bool) error {
	stat := os.Stat
	if noFollow {
		stat = os.Lstat
	}
	info, err := stat(path)
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() {
		return &os.PathError{Op: "open", Path: path, Err: ErrNonRegularFile}
	}
	return nil
}

func verifyRegularFile(f *os.File) (*os.File, error) {
	info, err := f.Stat()
	if err == nil && !info.Mode().IsRegular() {
		err = fmt.Errorf("%w: %s", ErrNonRegularFile, f.Name())
	}
	if err != nil {
		f.Close()
		return nil, err
	}
	return f, nil
}
