package xls

import (
	"encoding/binary"
	"fmt"
	"math"
	"regexp"
	"strconv"

	"time"
)

//content type
type contentHandler interface {
	String(*WorkBook) []string
	FirstCol() uint16
	LastCol() uint16
}

type Col struct {
	RowB      uint16
	FirstColB uint16
}

type Coler interface {
	Row() uint16
}

func (c *Col) Row() uint16 {
	return c.RowB
}

func (c *Col) FirstCol() uint16 {
	return c.FirstColB
}

func (c *Col) LastCol() uint16 {
	return c.FirstColB
}

func (c *Col) String(wb *WorkBook) []string {
	return []string{"default"}
}

type XfRk struct {
	Index uint16
	Rk    RK
}

// formatLiteral matches the parts of a cell format that are shown as they are, not
// interpreted: quoted or escaped text, and brackets (color, language, currency).
var formatLiteral = regexp.MustCompile(`"[^"]*"|\[[^\]]*\]|[\\_*].`)

// dateFormat matches a cell format, without its literals, that shows a date: only date and
// time marks, with a day or a year. "m" alone is not enough: it also stands for minutes.
var dateFormat = regexp.MustCompile(`(?i)^(?:[^a-z]|[dmyhsap])*[dy](?:[^a-z]|[dmyhsap])*$`)

// isDateFormat reports whether a custom (id >= 164) cell format shows a date. A nil
// formatter (id present in the XF but missing from the workbook's Formats table) is not
// one, matching the historical fallback behaviour.
func isDateFormat(formatter *Format) bool {
	if formatter == nil {
		return false
	}

	return dateFormat.MatchString(formatLiteral.ReplaceAllString(formatter.str, ""))
}

// showsDate reports whether the cells with the XF at index show a date.
func (wb *WorkBook) showsDate(index uint16) bool {
	if int(index) >= len(wb.Xfs) {
		return false
	}

	// see http://www.openoffice.org/sc/excelfileformat.pdf Page #174
	fNo := wb.Xfs[index].formatNo()
	if fNo >= 164 { // user defined format
		return isDateFormat(wb.Formats[fNo])
	}

	return 14 <= fNo && fNo <= 17 || fNo == 22 ||
		27 <= fNo && fNo <= 36 || 50 <= fNo && fNo <= 58 // jp. date format
}

// dateText is a date cell in RFC 3339, whatever format the cell shows it in, so it can be
// parsed without knowing that format. The number loses precision: 10:20 is 10:19:59.99.
func (wb *WorkBook) dateText(number float64) string {
	return timeFromExcelTime(number, wb.dateMode == 1).Round(time.Second).Format(time.RFC3339)
}

func (xf *XfRk) String(wb *WorkBook) string {
	if !wb.showsDate(xf.Index) {
		return xf.Rk.String()
	}

	i, f, isFloat := xf.Rk.number()
	if !isFloat {
		f = float64(i)
	}

	return wb.dateText(f)
}

type RK uint32

func (rk RK) number() (intNum int64, floatNum float64, isFloat bool) {
	multiplied := rk & 1
	isInt := rk & 2
	val := int32(rk) >> 2
	if isInt == 0 {
		isFloat = true
		floatNum = math.Float64frombits(uint64(val) << 34)
		if multiplied != 0 {
			floatNum = floatNum / 100
		}
		return
	}
	if multiplied != 0 {
		isFloat = true
		floatNum = float64(val) / 100
		return
	}
	return int64(val), 0, false
}

func (rk RK) String() string {
	i, f, isFloat := rk.number()
	if isFloat {
		return strconv.FormatFloat(f, 'f', -1, 64)
	}
	return strconv.FormatInt(i, 10)
}

var ErrIsInt = fmt.Errorf("is int")

func (rk RK) Float() (float64, error) {
	_, f, isFloat := rk.number()
	if !isFloat {
		return 0, ErrIsInt
	}
	return f, nil
}

type MulrkCol struct {
	Col
	Xfrks    []XfRk
	LastColB uint16
}

func (c *MulrkCol) LastCol() uint16 {
	return c.LastColB
}

func (c *MulrkCol) String(wb *WorkBook) []string {
	var res = make([]string, len(c.Xfrks))
	for i := 0; i < len(c.Xfrks); i++ {
		xfrk := c.Xfrks[i]
		res[i] = xfrk.String(wb)
	}
	return res
}

type MulBlankCol struct {
	Col
	Xfs      []uint16
	LastColB uint16
}

func (c *MulBlankCol) LastCol() uint16 {
	return c.LastColB
}

func (c *MulBlankCol) String(wb *WorkBook) []string {
	return make([]string, len(c.Xfs))
}

type NumberCol struct {
	Col
	Index uint16
	Float float64
}

func (c *NumberCol) String(wb *WorkBook) []string {
	if wb.showsDate(c.Index) {
		return []string{wb.dateText(c.Float)}
	}

	return []string{strconv.FormatFloat(c.Float, 'f', -1, 64)}
}

type FormulaStringCol struct {
	Col
	RenderedValue string
}

func (c *FormulaStringCol) String(wb *WorkBook) []string {
	return []string{c.RenderedValue}
}

//str, err = wb.get_string(buf_item, size)
//wb.sst[offset_pre] = wb.sst[offset_pre] + str

type FormulaCol struct {
	Header struct {
		Col
		IndexXf uint16
		Result  [8]byte
		Flags   uint16
		_       uint32
	}
	Bts []byte
}

//number Get the cached result as a number cell, so it is formatted like any other.
//If the two last bytes are 0xFFFF, the result is a string, a boolean, an error or empty.
func (c *FormulaCol) number() (*NumberCol, bool) {
	result := c.Header.Result
	if result[6] == 0xFF && result[7] == 0xFF {
		return nil, false
	}
	return &NumberCol{
		Col:   c.Header.Col,
		Index: c.Header.IndexXf,
		Float: math.Float64frombits(binary.LittleEndian.Uint64(result[:])),
	}, true
}

func (c *FormulaCol) String(wb *WorkBook) []string {
	return []string{"FormulaCol"}
}

type RkCol struct {
	Col
	Xfrk XfRk
}

func (c *RkCol) String(wb *WorkBook) []string {
	return []string{c.Xfrk.String(wb)}
}

type LabelsstCol struct {
	Col
	Xf  uint16
	Sst uint32
}

func (c *LabelsstCol) String(wb *WorkBook) []string {
	return []string{wb.sst[int(c.Sst)]}
}

type labelCol struct {
	BlankCol
	Str string
}

func (c *labelCol) String(wb *WorkBook) []string {
	return []string{c.Str}
}

type BlankCol struct {
	Col
	Xf uint16
}

func (c *BlankCol) String(wb *WorkBook) []string {
	return []string{""}
}
