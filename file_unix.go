//go:build unix

package excel

import (
	"errors"
	"fmt"
	"os"
	"syscall"
)

func openRegularFile(path string, noFollow bool) (*os.File, error) {
	// Check before open to avoid opening known device nodes. Verify the opened
	// descriptor below as the path can change between the two operations.
	if err := checkRegularPath(path, noFollow); err != nil {
		return nil, err
	}
	flags := syscall.O_RDONLY | syscall.O_NONBLOCK | syscall.O_CLOEXEC
	if noFollow {
		flags |= syscall.O_NOFOLLOW
	}
	fd, err := syscall.Open(path, flags, 0)
	if errors.Is(err, syscall.ELOOP) {
		return nil, fmt.Errorf("%w: %w", ErrNonRegularFile, err)
	}
	if err != nil {
		return nil, &os.PathError{Op: "open", Path: path, Err: err}
	}
	return verifyRegularFile(os.NewFile(uintptr(fd), path))
}
