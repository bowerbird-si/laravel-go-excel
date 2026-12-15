package excel

import (
	"os"
	"syscall"
)

func openRegularFile(path string, noFollow bool) (*os.File, error) {
	if err := checkRegularPath(path, noFollow); err != nil {
		return nil, err
	}
	name, err := syscall.UTF16PtrFromString(path)
	if err != nil {
		return nil, err
	}
	flags := uint32(syscall.FILE_ATTRIBUTE_NORMAL)
	if noFollow {
		flags |= syscall.FILE_FLAG_OPEN_REPARSE_POINT
	}
	handle, err := syscall.CreateFile(name, syscall.GENERIC_READ,
		syscall.FILE_SHARE_READ|syscall.FILE_SHARE_WRITE|syscall.FILE_SHARE_DELETE,
		nil, syscall.OPEN_EXISTING, flags, 0)
	if err != nil {
		return nil, &os.PathError{Op: "open", Path: path, Err: err}
	}
	kind, err := syscall.GetFileType(handle)
	if err == nil && kind != syscall.FILE_TYPE_DISK {
		err = ErrNonRegularFile
	}
	if err == nil && noFollow {
		var info syscall.ByHandleFileInformation
		err = syscall.GetFileInformationByHandle(handle, &info)
		if err == nil && info.FileAttributes&syscall.FILE_ATTRIBUTE_REPARSE_POINT != 0 {
			err = ErrNonRegularFile
		}
	}
	if err != nil {
		syscall.CloseHandle(handle)
		return nil, &os.PathError{Op: "open", Path: path, Err: err}
	}
	return verifyRegularFile(os.NewFile(uintptr(handle), path))
}
