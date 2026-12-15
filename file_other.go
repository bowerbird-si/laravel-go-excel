//go:build !unix && !windows

package excel

import (
	"fmt"
	"os"
	"runtime"
)

func openRegularFile(path string, noFollow bool) (*os.File, error) {
	if err := checkRegularPath(path, noFollow); err != nil {
		return nil, err
	}
	if noFollow {
		return nil, fmt.Errorf("%w: atomic no-follow open is unavailable on %s", ErrNonRegularFile, runtime.GOOS)
	}
	f, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	return verifyRegularFile(f)
}
