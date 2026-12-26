package xls

import "testing"

// A date is read as a date whatever format its cell shows it in, and the month is never
// mistaken for the day. Other custom formats keep the number.
func TestColCustomFormats(t *testing.T) {
	workbook, err := Open("testdata/custom/formats.xls", "utf-8")
	if err != nil {
		t.Fatal(err)
	}

	row := workbook.GetSheet(0).Row(0)

	for col, want := range []string{
		"2027-11-05T00:00:00Z", // dd/mm/yyyy
		"2027-11-05T00:00:00Z", // yyyy-mm-dd
		"2027-11-05T00:00:00Z", // d-m-yy
		"2027-11-05T00:00:00Z", // dddd d "de" mmmm "de" yyyy
		"2027-11-05T10:20:00Z", // dd/mm/yyyy hh:mm
		"0.21",                 // 0 %
		"12.5",                 // 0.0 "kg"
		"1500.5",               // [$$-2C0A] #,##0.00
		"0.4375",               // h:mm
	} {
		if got := row.Col(col); got != want {
			t.Errorf("Col(%d) = %q, want %q", col, got, want)
		}
	}
}

func TestIsDateFormat(t *testing.T) {
	for format, want := range map[string]bool{
		"dd/mm/yyyy;@":        true,
		`yyyy\-mm\-dd`:        true,
		"[$-2C0A]d-mmm-yy":    true,
		"M/D/YY h:mm AM/PM":   true,
		"General":             false,
		"Standard":            false, // General, in German
		"[Red]0.00":           false,
		`0.00 "unidades/día"`: false,
		`0\d`:                 false,
		"mm:ss":               false,
		"@":                   false,
	} {
		if got := isDateFormat(&Format{str: format}); got != want {
			t.Errorf("isDateFormat(%q) = %v, want %v", format, got, want)
		}
	}

	if isDateFormat(nil) {
		t.Error("a format missing from the workbook is not a date")
	}
}
