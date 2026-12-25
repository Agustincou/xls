package xls

import "testing"

// A text cell and a numeric one can render the same: IsText tells them apart.
func TestRowIsText(t *testing.T) {
	workbook, err := Open("testdata/text_numbers.xls", "utf-8")
	if err != nil {
		t.Fatal(err)
	}

	row := workbook.GetSheet(0).Row(0)

	for col, want := range []struct {
		value string
		text  bool
	}{
		{"1.500", true},    // text
		{"1500.5", false},  // number
		{"1.500", true},    // formula with a text result
		{"12", false},      // number stored as RK
		{"2250.75", false}, // formula with a numeric result
		{"", false},        // missing cell
	} {
		if got := row.Col(col); got != want.value {
			t.Errorf("Col(%d) = %q, want %q", col, got, want.value)
		}

		if got := row.IsText(col); got != want.text {
			t.Errorf("IsText(%d) = %v, want %v", col, got, want.text)
		}
	}
}
