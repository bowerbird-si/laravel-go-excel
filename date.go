package excel

import (
	"math"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"
)

var (
	epoch1900 = time.Date(1899, 12, 31, 0, 0, 0, 0, time.UTC)
	epoch1904 = time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
)

// TimeToExcelSerial converts a wall-clock time to the Excel 1900 or 1904 date system.
func TimeToExcelSerial(value time.Time, date1904 bool) float64 {
	year, month, day := value.Date()
	midnight := time.Date(year, month, day, 0, 0, 0, 0, time.UTC)
	epoch := epoch1900
	if date1904 {
		epoch = epoch1904
	}
	days := (midnight.Unix() - epoch.Unix()) / 86400
	if !date1904 && days >= 60 {
		days++
	}
	seconds := value.Hour()*3600 + value.Minute()*60 + value.Second()
	return float64(days) + (float64(seconds)+float64(value.Nanosecond())/1e9)/86400
}

// ExcelSerialToTime converts a serial to UTC. The fictitious 1900-02-29 maps
// to 1900-02-28 because time.Time cannot represent it.
func ExcelSerialToTime(serial float64, date1904 bool) time.Time {
	if math.IsNaN(serial) || serial < -4_000_000 || serial > 4_000_000 {
		return time.Time{}
	}
	days := math.Floor(serial)
	epoch := epoch1900
	if date1904 {
		epoch = epoch1904
	} else if days >= 60 {
		days--
	}
	nanos := math.Round((serial - math.Floor(serial)) * float64(24*time.Hour))
	return time.Unix(epoch.Unix()+int64(days)*86400, int64(nanos)).UTC()
}

// Excel accepts custom format codes shorter than 255 characters.
func validNumberFormat(format string) bool { return utf8.RuneCountInString(format) < 255 }

var builtinDateFormats = map[int]string{
	14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
	20: "h:mm", 21: "h:mm:ss", 22: "m/d/yy h:mm", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0",
}

type dateToken struct{ code, text string }

func dateTokens(format string) []dateToken {
	var tokens []dateToken
	for i := 0; i < len(format); {
		c := format[i]
		switch c {
		case ';':
			return tokens
		case '"':
			start := i + 1
			i++
			for i < len(format) && format[i] != '"' {
				i++
			}
			tokens = append(tokens, dateToken{text: format[start:i]})
			if i < len(format) {
				i++
			}
		case '\\', '_', '*':
			i++
			if i < len(format) {
				if c == '\\' {
					tokens = append(tokens, dateToken{text: format[i : i+1]})
				}
				i++
			}
		case '[':
			end := strings.IndexByte(format[i:], ']')
			if end < 0 {
				return tokens
			}
			token := strings.ToLower(format[i+1 : i+end])
			switch token {
			case "h", "hh", "m", "mm", "s", "ss":
				tokens = append(tokens, dateToken{code: "[" + token + "]"})
			}
			i += end + 1
		default:
			if len(format)-i >= 5 && strings.EqualFold(format[i:i+5], "AM/PM") {
				tokens = append(tokens, dateToken{code: "am/pm", text: format[i : i+5]})
				i += 5
				continue
			}
			if len(format)-i >= 3 && strings.EqualFold(format[i:i+3], "A/P") {
				tokens = append(tokens, dateToken{code: "a/p", text: format[i : i+3]})
				i += 3
				continue
			}
			start := i
			lower := func(b byte) byte {
				if b >= 'A' && b <= 'Z' {
					return b + ('a' - 'A')
				}
				return b
			}
			i++
			if strings.ContainsRune("ymdhs0", rune(lower(c))) {
				for i < len(format) && lower(format[i]) == lower(c) {
					i++
				}
				tokens = append(tokens, dateToken{code: strings.ToLower(format[start:i])})
			} else {
				tokens = append(tokens, dateToken{text: format[start:i]})
			}
		}
	}
	return tokens
}

func isDateFormat(format string) bool {
	for _, token := range dateTokens(format) {
		if token.code != "" && token.code[0] != '0' {
			return true
		}
	}
	return false
}

func isElapsedFormat(format string) bool {
	for _, part := range dateTokens(format) {
		if strings.HasPrefix(part.code, "[") {
			return true
		}
	}
	return false
}

func formatExcelDate(value time.Time, serial float64, date1904 bool, format string) string {
	tokens := dateTokens(format)
	ampm := false
	for _, token := range tokens {
		ampm = ampm || token.code == "am/pm" || token.code == "a/p"
	}
	var out strings.Builder
	prev := ""
	for i, token := range tokens {
		code := token.code
		if code == "" {
			out.WriteString(token.text)
			continue
		}
		length := len(code)
		day := value.Day()
		if !date1904 && math.Floor(serial) == 60 {
			day = 29
		}
		switch code[0] {
		case 'y':
			if length <= 2 {
				out.WriteString(value.Format("06"))
			} else {
				out.WriteString(value.Format("2006"))
			}
		case 'd':
			switch length {
			case 1, 2:
				out.WriteString(paddedInt(day, length))
			case 3:
				out.WriteString(value.Format("Mon"))
			default:
				out.WriteString(value.Format("Monday"))
			}
		case 'm':
			next := ""
			for _, later := range tokens[i+1:] {
				if later.code != "" {
					next = later.code
					break
				}
			}
			if strings.HasPrefix(strings.TrimPrefix(prev, "["), "h") || strings.HasPrefix(strings.TrimPrefix(next, "["), "s") {
				out.WriteString(paddedInt(value.Minute(), length))
			} else {
				switch length {
				case 1, 2:
					out.WriteString(paddedInt(int(value.Month()), length))
				case 3:
					out.WriteString(value.Format("Jan"))
				case 4:
					out.WriteString(value.Format("January"))
				default:
					out.WriteString(value.Month().String()[:1])
				}
			}
		case 'h':
			hour := value.Hour()
			if ampm {
				hour = (hour+11)%12 + 1
			}
			out.WriteString(paddedInt(hour, length))
		case 's':
			out.WriteString(paddedInt(value.Second(), length))
		case '[':
			unit := map[byte]float64{'h': 24, 'm': 1440, 's': 86400}[code[1]]
			out.WriteString(paddedInt64(int64(math.Floor(serial*unit+1e-8)), length-2))
		case 'a':
			marker := value.Format("PM")
			if code == "a/p" {
				marker = marker[:1]
			}
			if token.text == strings.ToLower(token.text) {
				marker = strings.ToLower(marker)
			}
			out.WriteString(marker)
		case '0':
			fraction := paddedInt(value.Nanosecond(), 9)
			out.WriteString(fraction[:min(9, length)])
			if length > 9 {
				out.WriteString(strings.Repeat("0", length-9))
			}
		}
		prev = code
	}
	return out.String()
}

func paddedInt(n, width int) string { return paddedInt64(int64(n), width) }
func paddedInt64(n int64, width int) string {
	s := strconv.FormatInt(n, 10)
	if len(s) < width {
		return strings.Repeat("0", width-len(s)) + s
	}
	return s
}
