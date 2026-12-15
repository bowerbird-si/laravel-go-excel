package excel

import (
	"archive/zip"
	"bufio"
	"bytes"
	"cmp"
	"compress/flate"
	"encoding/binary"
	"errors"
	"fmt"
	"hash"
	"hash/crc32"
	"io"
	"path"
	"slices"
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
	directory, err := checkZipDirectory(r, size, limits.MaxZipEntries)
	if err != nil {
		return nil, err
	}
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, fmt.Errorf("%w: %w", ErrInvalidArchive, err)
	}
	z := &guardedZip{files: make(map[string]*zip.File, len(zr.File)), limits: limits, sizes: make(map[string]int64)}
	type extent struct{ start, end uint64 }
	extents := make([]extent, 0, len(zr.File))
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
		offset, err := f.DataOffset()
		if err != nil || offset < 0 || uint64(offset) > directory || f.CompressedSize64 > directory-uint64(offset) {
			return nil, fmt.Errorf("%w: compressed extent for %q", ErrInvalidArchive, name)
		}
		if f.Method == zip.Store && f.CompressedSize64 != f.UncompressedSize64 {
			return nil, fmt.Errorf("%w: stored size mismatch for %q", ErrInvalidArchive, name)
		}
		extents = append(extents, extent{uint64(offset), uint64(offset) + f.CompressedSize64})
		z.files[key] = f
	}
	slices.SortFunc(extents, func(a, b extent) int {
		if result := cmp.Compare(a.start, b.start); result != 0 {
			return result
		}
		return cmp.Compare(a.end, b.end)
	})
	for i := 1; i < len(extents); i++ {
		if extents[i-1].end > extents[i].start {
			return nil, fmt.Errorf("%w: overlapping compressed extents", ErrInvalidArchive)
		}
	}
	return z, nil
}

// Scan central directory records before archive/zip allocates a File for each one.
// The end record count alone cannot bound allocations for dishonest archives.
func checkZipDirectory(r io.ReaderAt, size int64, maxEntries int) (uint64, error) {
	if size < zipEndSize {
		return 0, ErrInvalidArchive
	}
	tail := make([]byte, int(min(size, zipEndSize+65535)))
	if _, err := r.ReadAt(tail, size-int64(len(tail))); err != nil {
		return 0, fmt.Errorf("%w: %w", ErrInvalidArchive, err)
	}
	sig := []byte("PK\x05\x06")
	end := bytes.Index(tail, sig)
	if end < 0 || len(tail)-end < zipEndSize || bytes.Contains(tail[end+len(sig):], sig) ||
		end+zipEndSize+int(binary.LittleEndian.Uint16(tail[end+20:])) != len(tail) {
		return 0, ErrInvalidArchive
	}
	eocd := tail[end:]
	order := binary.LittleEndian
	if order.Uint16(eocd[4:]) != 0 || order.Uint16(eocd[6:]) != 0 || order.Uint16(eocd[8:]) != order.Uint16(eocd[10:]) {
		return 0, ErrInvalidArchive
	}
	count, length, offset := uint64(order.Uint16(eocd[10:])), uint64(order.Uint32(eocd[12:])), uint64(order.Uint32(eocd[16:]))
	stop := uint64(size - int64(len(tail)-end))
	needsZip64 := count == 65535 || length == 0xffffffff || offset == 0xffffffff
	var loc [20]byte
	if stop >= 20 {
		if _, err := r.ReadAt(loc[:], int64(stop-20)); err != nil {
			return 0, ErrInvalidArchive
		}
	}
	hasLocator := string(loc[:4]) == "PK\x06\x07"
	if needsZip64 != hasLocator {
		// archive/zip consults the locator only when a legacy field is saturated.
		return 0, ErrInvalidArchive
	}
	if hasLocator {
		zip64 := order.Uint64(loc[8:])
		var record [56]byte
		// The locator must point to a complete ZIP64 end record that ends
		// exactly at the locator, including any extensible data.
		if order.Uint32(loc[4:]) != 0 || order.Uint32(loc[16:]) != 1 ||
			stop < 20+uint64(len(record)) || zip64 > stop-20-uint64(len(record)) {
			return 0, ErrInvalidArchive
		}
		tailStart := size - int64(len(tail))
		if !uniqueZip64Signature(tail, "PK\x06\x06", int64(zip64)-tailStart) ||
			!uniqueZip64Signature(tail, "PK\x06\x07", int64(stop-20)-tailStart) {
			return 0, ErrInvalidArchive
		}
		if _, err := r.ReadAt(record[:], int64(zip64)); err != nil || string(record[:4]) != "PK\x06\x06" ||
			order.Uint64(record[4:]) != stop-20-zip64-12 || order.Uint32(record[16:]) != 0 ||
			order.Uint32(record[20:]) != 0 || order.Uint64(record[24:]) != order.Uint64(record[32:]) {
			return 0, ErrInvalidArchive
		}
		count64, length64, offset64 := order.Uint64(record[32:]), order.Uint64(record[40:]), order.Uint64(record[48:])
		if (count != 65535 && count != count64) || (length != 0xffffffff && length != length64) ||
			(offset != 0xffffffff && offset != offset64) {
			return 0, ErrInvalidArchive
		}
		count, length, offset = count64, length64, offset64
		stop = zip64
	}
	if count > uint64(maxEntries) {
		return 0, ErrZipBomb
	}
	if offset > stop || length != stop-offset {
		return 0, ErrInvalidArchive
	}
	var header [46]byte
	entries := 0
	for position := offset; position < stop; {
		if stop-position < 46 {
			return 0, ErrInvalidArchive
		}
		if _, err := r.ReadAt(header[:], int64(position)); err != nil || string(header[:4]) != "PK\x01\x02" {
			return 0, ErrInvalidArchive
		}
		position += 46 + uint64(order.Uint16(header[28:])) + uint64(order.Uint16(header[30:])) + uint64(order.Uint16(header[32:]))
		if position > stop {
			return 0, ErrInvalidArchive
		}
		entries++
		if entries > maxEntries {
			return 0, ErrZipBomb
		}
	}
	if uint64(entries) != count {
		return 0, ErrInvalidArchive
	}
	return offset, nil
}

// A long ZIP comment can put the actual ZIP64 records outside the tail.
func uniqueZip64Signature(tail []byte, signature string, expected int64) bool {
	sig := []byte(signature)
	first := bytes.Index(tail, sig)
	if expected < 0 {
		return first == -1
	}
	return int64(first) == expected && !bytes.Contains(tail[first+len(sig):], sig)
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
	part := &zipPart{archive: z, name: name, maxBytes: maxBytes, checksum: crc32.NewIEEE(),
		expectedCRC: f.CRC32, expectedSize: f.UncompressedSize64, expectedCompressed: int64(f.CompressedSize64)}
	switch f.Method {
	case zip.Store:
		part.ReadCloser = io.NopCloser(raw)
	case zip.Deflate:
		part.raw = &countingZipReader{Reader: raw}
		part.buffer = bufio.NewReaderSize(part.raw, 4096)
		part.ReadCloser = flate.NewReader(part.buffer)
	default:
		return nil, fmt.Errorf("%w: %w", ErrInvalidArchive, zip.ErrAlgorithm)
	}
	return part, nil
}

type countingZipReader struct {
	io.Reader
	n int64
}

func (r *countingZipReader) Read(dst []byte) (int, error) {
	n, err := r.Reader.Read(dst)
	r.n += int64(n)
	return n, err
}

type zipPart struct {
	io.ReadCloser
	archive            *guardedZip
	name               string
	size, maxBytes     int64
	checksum           hash.Hash32
	expectedCRC        uint32
	expectedSize       uint64
	expectedCompressed int64
	raw                *countingZipReader
	buffer             *bufio.Reader
	err                error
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
	if int64(n) > remaining {
		p.err = fmt.Errorf("%w: part %q", ErrZipBomb, p.name)
		return 0, p.err
	}
	p.size += int64(n)
	z := p.archive
	if p.raw != nil {
		// flate uses ReadByte. Exclude prefetched bytes it has not consumed.
		consumed := p.raw.n - int64(p.buffer.Buffered())
		if p.size > z.limits.RatioCheckFloorBytes && float64(p.size) > float64(consumed)*z.limits.MaxCompressionRatio {
			p.err = fmt.Errorf("%w: compression ratio for %q", ErrZipBomb, p.name)
			return 0, p.err
		}
		if errors.Is(err, io.EOF) && consumed != p.expectedCompressed {
			p.err = fmt.Errorf("%w: compressed size mismatch for %q", ErrInvalidArchive, p.name)
			return 0, p.err
		}
	}
	z.mu.Lock()
	defer z.mu.Unlock()
	increase := max(int64(0), p.size-z.sizes[p.name])
	if increase > z.limits.MaxTotalUncompressedBytes-z.total {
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
