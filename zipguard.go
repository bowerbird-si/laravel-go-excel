package excel

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"encoding/binary"
	"errors"
	"fmt"
	"hash"
	"hash/crc32"
	"io"
	"path"
	"strings"
	"sync"
)

const zipEndSize = 22

var oleSignature = []byte{0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1}

type guardedZip struct {
	files  map[string]*zip.File
	limits Limits
	mu     sync.Mutex
	sizes  map[string]int64
	total  int64
}

func archivePath(name string) (string, error) {
	if name == "" || strings.ContainsAny(name, "\\\x00:") || strings.HasPrefix(name, "/") {
		return "", fmt.Errorf("%w: invalid part path %q", ErrInvalidArchive, name)
	}
	for segment := range strings.SplitSeq(name, "/") {
		if segment == ".." {
			return "", fmt.Errorf("%w: traversing part path %q", ErrInvalidArchive, name)
		}
	}
	cleaned := path.Clean(name)
	if cleaned == "." {
		return "", ErrInvalidArchive
	}
	return cleaned, nil
}

func openGuardedZip(r io.ReaderAt, size int64, limits Limits) (*guardedZip, error) {
	z, err := indexZip(r, size, limits)
	if err != nil {
		return nil, err
	}
	var declaredTotal uint64
	for _, f := range z.files {
		size := f.UncompressedSize64
		if size > uint64(limits.MaxEntryBytes) ||
			size > uint64(limits.RatioCheckFloorBytes) && float64(size) > float64(f.CompressedSize64)*limits.MaxCompressionRatio {
			return nil, fmt.Errorf("%w: part %q", ErrZipBomb, f.Name)
		}
		if size > uint64(limits.MaxTotalUncompressedBytes)-declaredTotal {
			return nil, ErrZipBomb
		}
		declaredTotal += size
	}
	return z, nil
}

func indexZip(r io.ReaderAt, size int64, limits Limits) (*guardedZip, error) {
	if r == nil || size < 0 {
		return nil, ErrInvalidArchive
	}
	if size > limits.MaxArchiveBytes {
		return nil, fmt.Errorf("%w: archive size %d exceeds %d", ErrZipBomb, size, limits.MaxArchiveBytes)
	}
	var signature [8]byte
	if n, _ := r.ReadAt(signature[:], 0); n == len(signature) && bytes.Equal(signature[:], oleSignature) {
		return nil, ErrEncryptedFile
	}
	if err := checkZipDirectory(r, size, limits.MaxZipEntries); err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, fmt.Errorf("%w: %w", ErrInvalidArchive, err)
	}
	z := &guardedZip{files: make(map[string]*zip.File, len(zr.File)), limits: limits, sizes: make(map[string]int64)}
	for _, f := range zr.File {
		name, err := archivePath(f.Name)
		if err != nil {
			return nil, err
		}
		key := strings.ToLower(name)
		if z.files[key] != nil {
			return nil, fmt.Errorf("%w: duplicate part %q", ErrInvalidArchive, name)
		}
		if f.Flags&1 != 0 {
			return nil, ErrEncryptedFile
		}
		z.files[key] = f
	}
	return z, nil
}

// Scan central directory records before archive/zip allocates a File for each one.
// The end record count alone cannot bound allocations for dishonest archives.
func checkZipDirectory(r io.ReaderAt, size int64, maxEntries int) error {
	if size < zipEndSize {
		return ErrInvalidArchive
	}
	tail := make([]byte, int(min(size, zipEndSize+65535)))
	if _, err := r.ReadAt(tail, size-int64(len(tail))); err != nil {
		return fmt.Errorf("%w: %w", ErrInvalidArchive, err)
	}
	end := len(tail) - zipEndSize
	for ; end >= 0; end-- {
		if bytes.Equal(tail[end:end+4], []byte("PK\x05\x06")) && end+zipEndSize+int(binary.LittleEndian.Uint16(tail[end+20:])) == len(tail) {
			break
		}
	}
	if end < 0 {
		return ErrInvalidArchive
	}
	eocd := tail[end:]
	order := binary.LittleEndian
	if order.Uint16(eocd[4:]) != 0 || order.Uint16(eocd[6:]) != 0 || order.Uint16(eocd[8:]) != order.Uint16(eocd[10:]) {
		return ErrInvalidArchive
	}
	count, length, offset := uint64(order.Uint16(eocd[10:])), uint64(order.Uint32(eocd[12:])), uint64(order.Uint32(eocd[16:]))
	stop := uint64(size - int64(len(tail)-end))
	if count == 65535 || length == 0xffffffff || offset == 0xffffffff {
		var loc [20]byte
		if stop < 20 {
			return ErrInvalidArchive
		}
		if _, err := r.ReadAt(loc[:], int64(stop-20)); err != nil || string(loc[:4]) != "PK\x06\x07" || order.Uint32(loc[4:]) != 0 || order.Uint32(loc[16:]) != 1 {
			return ErrInvalidArchive
		}
		zip64 := order.Uint64(loc[8:])
		var record [56]byte
		if zip64 > stop-20 || stop-20-zip64 < 56 {
			return ErrInvalidArchive
		}
		if _, err := r.ReadAt(record[:], int64(zip64)); err != nil || string(record[:4]) != "PK\x06\x06" || order.Uint32(record[16:]) != 0 || order.Uint32(record[20:]) != 0 || order.Uint64(record[24:]) != order.Uint64(record[32:]) {
			return ErrInvalidArchive
		}
		count, length, offset = order.Uint64(record[32:]), order.Uint64(record[40:]), order.Uint64(record[48:])
		stop = zip64
	}
	if count > uint64(maxEntries) {
		return ErrZipBomb
	}
	if offset > stop || length != stop-offset {
		return ErrInvalidArchive
	}
	var header [46]byte
	entries := 0
	for position := offset; position < stop; {
		if stop-position < 46 {
			return ErrInvalidArchive
		}
		if _, err := r.ReadAt(header[:], int64(position)); err != nil || string(header[:4]) != "PK\x01\x02" {
			return ErrInvalidArchive
		}
		position += 46 + uint64(order.Uint16(header[28:])) + uint64(order.Uint16(header[30:])) + uint64(order.Uint16(header[32:]))
		if position > stop {
			return ErrInvalidArchive
		}
		entries++
		if entries > maxEntries {
			return ErrZipBomb
		}
	}
	if uint64(entries) != count {
		return ErrInvalidArchive
	}
	return nil
}

func (z *guardedZip) open(name string) (io.ReadCloser, error) {
	name = strings.ToLower(name)
	f := z.files[name]
	if f == nil {
		return nil, fmt.Errorf("%w: missing part %q", ErrInvalidArchive, name)
	}
	raw, err := f.OpenRaw()
	if err != nil {
		return nil, fmt.Errorf("%w: %w", ErrInvalidArchive, err)
	}
	maxBytes := min(z.limits.MaxEntryBytes, z.limits.MaxTotalUncompressedBytes)
	ratio := float64(f.CompressedSize64) * z.limits.MaxCompressionRatio
	if ratio < float64(maxBytes) {
		maxBytes = min(maxBytes, max(int64(ratio), z.limits.RatioCheckFloorBytes))
	}
	var r io.ReadCloser
	switch f.Method {
	case zip.Store:
		r = io.NopCloser(raw)
	case zip.Deflate:
		r = flate.NewReader(raw)
	default:
		return nil, fmt.Errorf("%w: %w", ErrInvalidArchive, zip.ErrAlgorithm)
	}
	return &zipPart{ReadCloser: r, archive: z, name: name, maxBytes: maxBytes,
		checksum: crc32.NewIEEE(), expectedCRC: f.CRC32, expectedSize: f.UncompressedSize64}, nil
}

type zipPart struct {
	io.ReadCloser
	archive        *guardedZip
	name           string
	size, maxBytes int64
	checksum       hash.Hash32
	expectedCRC    uint32
	expectedSize   uint64
	err            error
}

func (p *zipPart) Read(dst []byte) (int, error) {
	if p.err != nil {
		return 0, p.err
	}
	remaining := p.maxBytes - p.size
	if int64(len(dst)) > remaining {
		dst = dst[:int(remaining)+1]
	}
	n, err := p.ReadCloser.Read(dst)
	p.size += int64(n)
	z := p.archive
	z.mu.Lock()
	defer z.mu.Unlock()
	increase := max(int64(0), p.size-z.sizes[p.name])
	if p.size > p.maxBytes || increase > z.limits.MaxTotalUncompressedBytes-z.total {
		p.err = fmt.Errorf("%w: part %q", ErrZipBomb, p.name)
		return 0, p.err
	}
	z.sizes[p.name] = max(p.size, z.sizes[p.name])
	z.total += increase
	_, _ = p.checksum.Write(dst[:n])
	if errors.Is(err, io.EOF) {
		switch {
		case uint64(p.size) != p.expectedSize:
			err = zip.ErrFormat
		case p.checksum.Sum32() != p.expectedCRC:
			err = zip.ErrChecksum
		}
	}
	if err != nil && !errors.Is(err, io.EOF) {
		p.err = fmt.Errorf("%w: %w", ErrInvalidArchive, err)
		err = p.err
	}
	return n, err
}
