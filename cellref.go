package excel

import "strconv"

const (
	maxExcelColumns = 16384
	maxExcelRows    = 1048576
)

// ColumnIndex converts Excel column letters to a one-based index. ColumnIndex("AA") returns 27.
func ColumnIndex(ref string) (int, error) {
	if len(ref) < 1 || len(ref) > 3 {
		return 0, ErrInvalidColumnRef
	}
	var index int
	for _, c := range ref {
		if c >= 'a' && c <= 'z' {
			c -= 'a' - 'A'
		}
		if c < 'A' || c > 'Z' {
			return 0, ErrInvalidColumnRef
		}
		index = index*26 + int(c-'A'+1)
	}
	if index > maxExcelColumns {
		return 0, ErrInvalidColumnRef
	}
	return index, nil
}

// ColumnLetters converts a one-based index to Excel column letters. ColumnLetters(27) returns "AA".
func ColumnLetters(index int) (string, error) {
	if index < 1 || index > maxExcelColumns {
		return "", ErrInvalidColumnRef
	}
	var letters [3]byte
	i := len(letters)
	for index > 0 {
		index--
		i--
		letters[i] = 'A' + byte(index%26)
		index /= 26
	}
	return string(letters[i:]), nil
}

// ParseCellRef returns the one-based column and row of a reference such as "B3".
func ParseCellRef(ref string) (col, row int, err error) {
	i := 0
	for i < len(ref) && i < 3 && (ref[i] >= 'A' && ref[i] <= 'Z' || ref[i] >= 'a' && ref[i] <= 'z') {
		i++
	}
	col, err = ColumnIndex(ref[:i])
	if err != nil || len(ref)-i < 1 || len(ref)-i > 7 || ref[i] < '1' || ref[i] > '9' {
		return 0, 0, ErrInvalidColumnRef
	}
	for ; i < len(ref); i++ {
		c := ref[i]
		if c < '0' || c > '9' {
			return 0, 0, ErrInvalidColumnRef
		}
		row = row*10 + int(c-'0')
	}
	if row > maxExcelRows {
		return 0, 0, ErrInvalidColumnRef
	}
	return col, row, nil
}

// FormatCellRef formats one-based coordinates. FormatCellRef(2, 3) returns "B3".
func FormatCellRef(col, row int) (string, error) {
	letters, err := ColumnLetters(col)
	if err != nil || row < 1 || row > maxExcelRows {
		return "", ErrInvalidColumnRef
	}
	return letters + strconv.Itoa(row), nil
}
