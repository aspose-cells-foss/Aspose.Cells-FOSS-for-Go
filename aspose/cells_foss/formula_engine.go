package cells_foss

import (
	"errors"
	"fmt"
	"math"
	"math/big"
	"sort"
	"strconv"
	"strings"
	"unicode/utf8"
)

// CalculateFormula evaluates a formula expression against the data in ws and
// returns the computed result.  Only a limited set of aggregation functions is
// supported; other formulas return an error.
//
// Supported functions:
//   - SUM(ref, …)
//   - AVERAGE(ref, …)
//   - MAX(ref, …)
//   - MIN(ref, …)
//   - COUNT(ref, …)
//   - CONCAT(ref, …)
//   - IF(condition, true_val, false_val)
//   - COUNTIF(range, criteria)
//   - VLOOKUP(value, range, col_index, [range_lookup])
//   - ROUND(number, decimals)
//   - ABS(number)
//   - POWER(base, exponent)
//   - SQRT(number)
//   - LEN(text_or_cell)
//   - LEFT(text_or_cell, num_chars)
//   - RIGHT(text_or_cell, num_chars)
//   - MID(text_or_cell, start_num, num_chars)
//   - UPPER(text_or_cell)
//   - LOWER(text_or_cell)
//   - AND(condition1, condition2, ...)
//   - OR(condition1, condition2, ...)
//   - NOT(condition)
//   - SUMIF(range, criteria[, sum_range])
//   - COUNTIFS(range1, criteria1, ...) / SUMIFS(sum_range, range1, criteria1, ...)
//   - AVERAGEIF(range, criteria[, average_range]) / AVERAGEIFS(...)
//   - MAXIFS(max_range, range1, criteria1, ...) / MINIFS(...)
//   - IFERROR(value, fallback) / IFNA(value, fallback)
//   - IFS(condition1, value1, ...) — no true condition yields #N/A
//   - INT(number) / MOD(number, divisor) — MOD takes the divisor's sign
//   - SUMPRODUCT(array1, array2, ...) — dimension mismatch yields #VALUE!
//   - TRIM / SUBSTITUTE / FIND / SEARCH / REPT / VALUE / EXACT / CONCATENATE
//   - DATE / YEAR / MONTH / DAY / HOUR / MINUTE / SECOND / TODAY / NOW
//     (1900 date system; serials below 61 are rejected as #NUM!)
//   - TEXT(value, format_code) — a fixed set of format codes is supported
//     (General, 0, 0.0, 0.00, #,##0, #,##0.00, 0%, 0.00%, $#,##0,
//     $#,##0.00, yyyy-mm-dd, mm-dd-yy, h:mm AM/PM, h:mm, mm:ss, [h]:mm:ss);
//     unsupported codes are rejected with a *FormulaError
//
// References may be single cells ("A1"), ranges ("A1:A10" / "A1:C1"), or
// comma-separated combinations of both.  Numeric and string literals may be
// used anywhere a reference is accepted.  Non-numeric cells are silently
// ignored.  Empty ranges produce an error.
//
// Table structured references resolve against the tables of the workbook
// the worksheet belongs to: TableName[Column] (data body),
// TableName[[#Headers],[Column]], TableName[[#Data],[Column]] and
// TableName[[#All],[Column]], with case-insensitive table and column
// names. They are accepted wherever a range is, e.g. SUM(Sales[Amount]).
// Unknown tables or columns are reported as *FormulaError.
//
// Formulas that are not a single function call are evaluated as arithmetic
// expressions, e.g. "1+1", "A1*2", "SUM(A1:A3)+10", "(A1+A2)/2", "-B3".
// Supported operators: + - * / ^ (power), & (string concatenation), and the
// comparisons = <> < <= > >= which yield a bool, e.g. "A1>5", "1<>2".
//
// References may be qualified with a sheet name ("Sheet2!A1",
// "'My Sheet'!B2:C10"); the sheet is looked up in the workbook the passed
// worksheet belongs to. A reference to a sheet that does not exist produces
// an error.
//
// Evaluation follows Excel's error-value semantics: dividing by zero yields
// the ErrorValue #DIV/0! (not a Go error), SQRT of a negative number
// yields #NUM!, arithmetic on text yields #VALUE!, non-finite results
// (overflow, NaN) yield #NUM!, and error values propagate through
// arithmetic and aggregation.
//
// Excel's documented complexity limits are enforced: a formula longer than
// 8192 characters or nesting function calls more than 64 levels deep is
// rejected with a *FormulaError. Evaluation failures are reported as
// *FormulaError unless a more specific error type applies
// (*SheetNotFoundError, *CellNotFoundError, *InvalidRefError).
func CalculateFormula(formula string, ws *Worksheet) (interface{}, error) {
	if err := checkFormulaLimits(formula); err != nil {
		return nil, err
	}
	v, err := calculateFormula(formula, ws)
	var fe ErrorValue
	if errors.As(err, &fe) {
		return fe, nil // an Excel error value is a result, not a failure
	}
	if err != nil {
		err = asFormulaError(formula, err)
	}
	return v, err
}

// Excel's documented formula limits: at most 8192 characters and at most 64
// levels of function nesting. Enforcing both up front bounds the work a
// pathological formula can trigger.
const (
	maxFormulaLength   = 8192
	maxFunctionNesting = 64
)

// checkFormulaLimits rejects formulas that exceed Excel's length or
// function-nesting limits. Both checks are a single pass over the text, so
// deeply nested input fails fast instead of degrading evaluation.
func checkFormulaLimits(formula string) error {
	if n := utf8.RuneCountInString(formula); n > maxFormulaLength {
		return &FormulaError{Formula: formula, Reason: fmt.Sprintf(
			"formula length %d exceeds the Excel maximum of %d characters", n, maxFormulaLength)}
	}
	if d := functionNestingDepth(formula); d > maxFunctionNesting {
		return &FormulaError{Formula: formula, Reason: fmt.Sprintf(
			"function nesting depth %d exceeds the Excel maximum of %d levels", d, maxFunctionNesting)}
	}
	return nil
}

// functionNestingDepth returns the deepest level of nested function calls in
// a formula. Parentheses that group an expression instead of opening a call
// do not count, and text inside string literals is ignored.
func functionNestingDepth(s string) int {
	depth, maxDepth := 0, 0
	var callStack []bool // per open paren: whether it opened a function call
	inQuote := false
	for i := 0; i < len(s); i++ {
		c := s[i]
		if inQuote {
			if c == '"' {
				if i+1 < len(s) && s[i+1] == '"' {
					i++
					continue
				}
				inQuote = false
			}
			continue
		}
		switch c {
		case '"':
			inQuote = true
		case '(':
			isCall := false
			for j := i - 1; j >= 0; j-- {
				if s[j] == ' ' || s[j] == '\t' {
					continue
				}
				isCall = isASCIILetter(s[j]) || isASCIIDigit(s[j]) || s[j] == '_' || s[j] == '.'
				break
			}
			if isCall {
				depth++
				if depth > maxDepth {
					maxDepth = depth
				}
			}
			callStack = append(callStack, isCall)
		case ')':
			if n := len(callStack); n > 0 {
				if callStack[n-1] {
					depth--
				}
				callStack = callStack[:n-1]
			}
		}
	}
	return maxDepth
}

// asFormulaError reports an engine failure as a *FormulaError so callers can
// match it with errors.As. Errors that already carry a more specific type
// pass through unchanged.
func asFormulaError(formula string, err error) error {
	var fe *FormulaError
	var snf *SheetNotFoundError
	var cnf *CellNotFoundError
	var ire *InvalidRefError
	if errors.As(err, &fe) || errors.As(err, &snf) || errors.As(err, &cnf) || errors.As(err, &ire) {
		return err
	}
	return &FormulaError{
		Formula: formula,
		Reason:  strings.TrimPrefix(err.Error(), "formula: "),
		wrapped: err,
	}
}

func calculateFormula(formula string, ws *Worksheet) (interface{}, error) {
	formula = strings.TrimSpace(formula)
	if formula == "" {
		return nil, fmt.Errorf("formula: empty expression")
	}

	// A formula is either a single top-level function call or an arithmetic
	// expression (which may itself contain function calls as operands).
	funcName, argsText, isCall := splitTopLevelCall(formula)
	if !isCall {
		return evaluateValue(formula, ws)
	}

	args := splitFormulaArgs(argsText)
	if len(args) == 0 {
		return nil, fmt.Errorf("formula: %s requires at least one argument", funcName)
	}

	// For functions that need raw arguments (CONCAT, IF, COUNTIF, VLOOKUP),
	// pass args directly without pre-expanding to float64.
	switch funcName {
	case "CONCAT":
		return concatFunc(args, ws)
	case "IF":
		return ifFunc(args, ws)
	case "COUNTIF":
		return countIfFunc(args, ws)
	case "VLOOKUP":
		return vlookupFunc(args, ws)
	case "ROUND":
		return roundFunc(args, ws)
	case "ABS":
		return absFunc(args, ws)
	case "POWER":
		return powerFunc(args, ws)
	case "SQRT":
		return sqrtFunc(args, ws)
	case "LEN":
		return lenFunc(args, ws)
	case "LEFT":
		return leftFunc(args, ws)
	case "RIGHT":
		return rightFunc(args, ws)
	case "MID":
		return midFunc(args, ws)
	case "UPPER":
		return upperFunc(args, ws)
	case "LOWER":
		return lowerFunc(args, ws)
	case "AND":
		return andFunc(args, ws)
	case "OR":
		return orFunc(args, ws)
	case "NOT":
		return notFunc(args, ws)
	}

	// Extended library (functions_ext.go): criteria aggregation, logic,
	// math, text and date/time functions with raw (lazily evaluated) args.
	if impl, ok := extFunctions[funcName]; ok {
		return impl(args, ws)
	}

	// For numeric aggregation functions, expand all arguments to float64
	// values. Arguments may be ranges, cell references, literals, arithmetic
	// expressions, or nested function calls; non-numeric values are skipped.
	var values []float64
	for _, arg := range args {
		arg = strings.TrimSpace(arg)
		if isRangeArg(arg) {
			vals, err := resolveRange(arg, ws)
			if err != nil {
				return nil, fmt.Errorf("formula: %w", err)
			}
			values = append(values, vals...)
			continue
		}
		v, err := evaluateValue(arg, ws)
		if err != nil {
			var cnf *CellNotFoundError
			if errors.As(err, &cnf) {
				continue // an empty cell contributes nothing
			}
			// Direct arguments carry their failures into the result, like
			// in Excel: SUM(Nope!A1,5) must not silently drop the term.
			return nil, fmt.Errorf("formula: %w", err)
		}
		if fe, ok := v.(ErrorValue); ok {
			return fe, nil // error arguments propagate through aggregation
		}
		if f, ok := toFloat64(v); ok {
			values = append(values, f)
		}
	}

	// Apply the numeric function.
	switch funcName {
	case "SUM":
		return numericResult(sum(values)), nil
	case "AVERAGE":
		if len(values) == 0 {
			return nil, fmt.Errorf("formula: AVERAGE of empty range")
		}
		return numericResult(sum(values) / float64(len(values))), nil
	case "MAX":
		if len(values) == 0 {
			return nil, fmt.Errorf("formula: MAX of empty range")
		}
		return numericResult(max(values)), nil
	case "MIN":
		if len(values) == 0 {
			return nil, fmt.Errorf("formula: MIN of empty range")
		}
		return numericResult(min(values)), nil
	case "COUNT":
		return float64(len(values)), nil
	default:
		return nil, fmt.Errorf("formula: unsupported function %q", funcName)
	}
}

// ---------------------------------------------------------------------------
// Reference resolution
// ---------------------------------------------------------------------------

// Worksheet grid limits defined by ECMA-376: columns A..XFD (16384) and
// rows 1..1048576.
const (
	maxGridColumn = 16384
	maxGridRow    = 1048576
)

// parseRefStrict parses an A1-style reference into a zero-based column
// index and a 1-based row number, rejecting malformed text and references
// outside the worksheet grid.
func parseRefStrict(ref string) (col, row int, err error) {
	t := strings.ToUpper(strings.TrimSpace(ref))
	i := 0
	for i < len(t) && t[i] >= 'A' && t[i] <= 'Z' {
		i++
	}
	if i == 0 || i > 3 || i == len(t) {
		return 0, 0, &InvalidRefError{Ref: ref}
	}
	col = 0
	for j := 0; j < i; j++ {
		col = col*26 + int(t[j]-'A') + 1
	}
	n, convErr := strconv.Atoi(t[i:])
	if convErr != nil || n < 1 {
		return 0, 0, &InvalidRefError{Ref: ref}
	}
	if col > maxGridColumn || n > maxGridRow {
		return 0, 0, &InvalidRefError{Ref: ref}
	}
	return col - 1, n, nil
}

// rangeBounds parses a range like "A1:C10" into normalized, inclusive
// zero-based column and 1-based row bounds (start ≤ end on both axes).
func rangeBounds(rng string) (sCol, sRow, eCol, eRow int, err error) {
	parts := strings.SplitN(rng, ":", 2)
	if len(parts) != 2 {
		return 0, 0, 0, 0, fmt.Errorf("invalid range %q", rng)
	}
	sCol, sRow, err = parseRefStrict(parts[0])
	if err != nil {
		return 0, 0, 0, 0, err
	}
	eCol, eRow, err = parseRefStrict(parts[1])
	if err != nil {
		return 0, 0, 0, 0, err
	}
	if sCol > eCol {
		sCol, eCol = eCol, sCol
	}
	if sRow > eRow {
		sRow, eRow = eRow, sRow
	}
	return sCol, sRow, eCol, eRow, nil
}

// rangeCells returns the cells that exist within the inclusive bounds, in
// the order a rectangular walk would produce (column-major). It scans the
// worksheet's sparse cell map instead of the rectangle, so whole-sheet
// ranges like A1:XFD1048576 cost what the populated cells cost, not what
// the 17-billion-cell grid would.
func rangeCells(ws *Worksheet, sCol, sRow, eCol, eRow int) []*Cell {
	type placed struct {
		col, row int
		cell     *Cell
	}
	var found []placed
	for ref, cell := range ws.Cells().All() {
		c, r, err := parseRefStrict(ref)
		if err != nil {
			continue
		}
		if c >= sCol && c <= eCol && r >= sRow && r <= eRow {
			found = append(found, placed{col: c, row: r, cell: cell})
		}
	}
	sort.Slice(found, func(i, j int) bool {
		if found[i].col != found[j].col {
			return found[i].col < found[j].col
		}
		return found[i].row < found[j].row
	})
	out := make([]*Cell, len(found))
	for i, p := range found {
		out[i] = p.cell
	}
	return out
}

// resolveRange expands a range like "A1:A5" or "A1:C1" (or a structured
// reference) into the numeric values of every populated cell in the region.
// Empty and non-numeric cells are skipped; an ErrorValue in the range is
// returned as an error so callers can propagate it.
func resolveRange(rng string, ws *Worksheet) ([]float64, error) {
	cells, err := resolveRangeRaw(rng, ws)
	if err != nil {
		return nil, err
	}
	var values []float64
	for _, cell := range cells {
		if fe, ok := cell.Value.(ErrorValue); ok {
			return nil, fe // error values propagate through aggregation
		}
		v, err := cellToFloat(cell)
		if err != nil {
			continue // skip non-numeric cells
		}
		values = append(values, v)
	}
	return values, nil
}

// cellToFloat converts a cell's Value to float64.  String values that look
// like numbers are parsed; booleans (true=1, false=0) are accepted.
func cellToFloat(cell *Cell) (float64, error) {
	switch v := cell.Value.(type) {
	case nil:
		return 0, fmt.Errorf("empty")
	case float64:
		return v, nil
	case float32:
		return float64(v), nil
	case int:
		return float64(v), nil
	case int64:
		return float64(v), nil
	case string:
		if v == "" {
			return 0, fmt.Errorf("empty")
		}
		f, err := strconv.ParseFloat(strings.TrimSpace(v), 64)
		if err != nil {
			return 0, fmt.Errorf("not numeric: %q", v)
		}
		return f, nil
	case bool:
		if v {
			return 1, nil
		}
		return 0, nil
	default:
		s := fmt.Sprint(v)
		f, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
		if err != nil {
			return 0, fmt.Errorf("not numeric: %q", s)
		}
		return f, nil
	}
}

// ---------------------------------------------------------------------------
// Column conversion
// ---------------------------------------------------------------------------

// ColToNum converts a column letter (or letters) to a zero-based index.
// "A" → 0, "B" → 1, …, "Z" → 25, "AA" → 26.
func ColToNum(col string) int {
	col = strings.ToUpper(col)
	n := 0
	for _, ch := range col {
		n = n*26 + int(ch-'A') + 1
	}
	return n - 1
}

// NumToCol converts a zero-based column index to letters.
// 0 → "A", 25 → "Z", 26 → "AA".
func NumToCol(n int) string {
	var out strings.Builder
	n++ // convert to 1-based for the algorithm
	for n > 0 {
		n--
		out.WriteByte(byte('A' + n%26))
		n /= 26
	}
	// Reverse the string.
	s := out.String()
	runes := []rune(s)
	for i, j := 0, len(runes)-1; i < j; i, j = i+1, j-1 {
		runes[i], runes[j] = runes[j], runes[i]
	}
	return string(runes)
}

// colToNum is the internal alias for backward compatibility.
func colToNum(col string) int {
	return ColToNum(col)
}

// numToCol is the internal alias for backward compatibility.
func numToCol(n int) string {
	return NumToCol(n)
}

// ---------------------------------------------------------------------------
// Arithmetic helpers
// ---------------------------------------------------------------------------

func sum(vals []float64) float64 {
	var total float64
	for _, v := range vals {
		total += v
	}
	return total
}

// max returns the largest value. Seeding from the first element keeps ±Inf
// operands visible instead of clamping them to MaxFloat64, and a NaN
// operand short-circuits so numericResult can map it to #NUM!.
func max(vals []float64) float64 {
	if len(vals) == 0 {
		return 0
	}
	m := vals[0]
	for _, v := range vals[1:] {
		if math.IsNaN(v) {
			return v
		}
		if v > m {
			m = v
		}
	}
	return m
}

// min returns the smallest value; see max for the seeding rationale.
func min(vals []float64) float64 {
	if len(vals) == 0 {
		return 0
	}
	m := vals[0]
	for _, v := range vals[1:] {
		if math.IsNaN(v) {
			return v
		}
		if v < m {
			m = v
		}
	}
	return m
}

// ---------------------------------------------------------------------------
// Argument splitting and call detection
// ---------------------------------------------------------------------------

// splitFormulaArgs splits on commas at parenthesis depth zero, ignoring
// commas inside double-quoted string literals ("" is an escaped quote) and
// inside square brackets, so structured references like
// Table[[#All],[Column]] stay in one piece.
func splitFormulaArgs(s string) []string {
	var args []string
	depth := 0
	brackets := 0
	start := 0
	inQuote := false
	for i := 0; i < len(s); i++ {
		ch := s[i]
		if inQuote {
			if ch == '"' {
				if i+1 < len(s) && s[i+1] == '"' {
					i++ // escaped quote
					continue
				}
				inQuote = false
			}
			continue
		}
		switch ch {
		case '"':
			inQuote = true
		case '(':
			depth++
		case ')':
			depth--
		case '[':
			brackets++
		case ']':
			if brackets > 0 {
				brackets--
			}
		case ',':
			if depth == 0 && brackets == 0 {
				args = append(args, s[start:i])
				start = i + 1
			}
		}
	}
	args = append(args, s[start:])
	return args
}

// splitTopLevelCall reports whether formula is a single function call whose
// parentheses span the whole expression, e.g. "SUM(A1,B2)". Expressions like
// "SUM(A1)+1" return ok=false so the caller can treat them as arithmetic.
func splitTopLevelCall(formula string) (name, argsText string, ok bool) {
	paren := strings.IndexByte(formula, '(')
	if paren <= 0 || !strings.HasSuffix(formula, ")") {
		return "", "", false
	}
	name = strings.ToUpper(strings.TrimSpace(formula[:paren]))
	if !isFuncName(name) {
		return "", "", false
	}
	// The '(' must match the final ')' for this to be a single call.
	depth := 0
	inQuote := false
	for i := paren; i < len(formula); i++ {
		ch := formula[i]
		if inQuote {
			if ch == '"' {
				if i+1 < len(formula) && formula[i+1] == '"' {
					i++
					continue
				}
				inQuote = false
			}
			continue
		}
		switch ch {
		case '"':
			inQuote = true
		case '(':
			depth++
		case ')':
			depth--
			if depth == 0 {
				if i == len(formula)-1 {
					return name, strings.TrimSpace(formula[paren+1 : i]), true
				}
				return "", "", false
			}
		}
	}
	return "", "", false
}

// isFuncName reports whether s looks like a spreadsheet function name
// (letters, digits, '_' or '.', starting with a letter or '_').
func isFuncName(s string) bool {
	if s == "" {
		return false
	}
	for i := 0; i < len(s); i++ {
		c := s[i]
		switch {
		case c >= 'A' && c <= 'Z', c == '_':
		case c >= '0' && c <= '9', c == '.':
			if i == 0 {
				return false
			}
		default:
			return false
		}
	}
	return true
}

// isRangeArg reports whether arg is a plain range reference like "A1:C10",
// optionally sheet-qualified ("Sheet2!A1:C10"), or a table structured
// reference like "Sales[Amount]" — no double-quoted text, no nested calls,
// no arithmetic.
func isRangeArg(arg string) bool {
	if _, ok := parseStructuredRef(arg); ok {
		return true
	}
	if _, rest, has := stripSheetPrefix(arg); has {
		arg = rest
	}
	if !strings.Contains(arg, ":") || strings.ContainsAny(arg, `"()`) {
		return false
	}
	parts := strings.SplitN(arg, ":", 2)
	return isCellRefPattern(strings.TrimSpace(parts[0])) && isCellRefPattern(strings.TrimSpace(parts[1]))
}

// ---------------------------------------------------------------------------
// Sheet-qualified references
// ---------------------------------------------------------------------------

// workbook returns the Workbook the worksheet belongs to, or nil when it was
// created outside of a workbook context.
func (ws *Worksheet) workbook() *Workbook {
	if ws == nil || ws.cells == nil {
		return nil
	}
	return ws.cells.wb
}

// stripSheetPrefix splits a sheet-qualified reference ("Sheet2!A1",
// "'My Sheet'!B2:C10") into the sheet name and the reference that follows
// the "!". Inside a quoted name, ” is an escaped apostrophe. has is false
// when arg carries no sheet prefix.
func stripSheetPrefix(arg string) (sheet, rest string, has bool) {
	arg = strings.TrimSpace(arg)
	if strings.HasPrefix(arg, "'") {
		var b strings.Builder
		i := 1
		for i < len(arg) {
			if arg[i] == '\'' {
				if i+1 < len(arg) && arg[i+1] == '\'' {
					b.WriteByte('\'')
					i += 2
					continue
				}
				break
			}
			b.WriteByte(arg[i])
			i++
		}
		if i >= len(arg) {
			return "", "", false // unterminated quote
		}
		rest = arg[i+1:]
		if !strings.HasPrefix(rest, "!") {
			return "", "", false
		}
		return b.String(), strings.TrimSpace(rest[1:]), true
	}
	if idx := strings.IndexByte(arg, '!'); idx > 0 {
		return arg[:idx], strings.TrimSpace(arg[idx+1:]), true
	}
	return "", "", false
}

// lookupSheet finds a worksheet by name (case-insensitive, matching Excel)
// in the workbook ws belongs to.
func lookupSheet(name string, ws *Worksheet) (*Worksheet, error) {
	wb := ws.workbook()
	if wb == nil {
		return nil, fmt.Errorf("formula: cross-sheet reference to %q requires a worksheet attached to a Workbook", name)
	}
	for _, s := range wb.Worksheets {
		if strings.EqualFold(s.Name, name) {
			return s, nil
		}
	}
	return nil, &SheetNotFoundError{Name: name}
}

// resolveSheetRef maps a possibly sheet-qualified reference to the worksheet
// it points into plus the unqualified remainder. Without a "!" prefix the
// input worksheet and arg are returned unchanged.
func resolveSheetRef(arg string, ws *Worksheet) (*Worksheet, string, error) {
	sheet, rest, has := stripSheetPrefix(arg)
	if !has {
		return ws, arg, nil
	}
	target, err := lookupSheet(sheet, ws)
	if err != nil {
		return nil, "", err
	}
	return target, rest, nil
}

// isCellRefPattern reports whether s is an A1-style reference.
func isCellRefPattern(s string) bool {
	i := 0
	for i < len(s) && i < 3 && ((s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z')) {
		i++
	}
	if i == 0 || i == len(s) {
		return false
	}
	for ; i < len(s); i++ {
		if s[i] < '0' || s[i] > '9' {
			return false
		}
	}
	return true
}

// ---------------------------------------------------------------------------
// CONCAT function
// ---------------------------------------------------------------------------

func concatFunc(args []string, ws *Worksheet) (interface{}, error) {
	var result strings.Builder
	for _, arg := range args {
		arg = strings.TrimSpace(arg)
		if isRangeArg(arg) {
			// Range reference - get all cells
			cells, err := resolveRangeRaw(arg, ws)
			if err != nil {
				return nil, fmt.Errorf("formula: %w", err)
			}
			for _, cell := range cells {
				result.WriteString(cellToString(cell.Value))
			}
			continue
		}
		// Cell reference, literal, expression, or nested call.
		v, err := evaluateValue(arg, ws)
		if err != nil {
			continue // skip missing cells
		}
		result.WriteString(cellToString(v))
	}
	return result.String(), nil
}

func cellToString(v interface{}) string {
	if v == nil {
		return ""
	}
	switch val := v.(type) {
	case string:
		return val
	case float64:
		return formatFormulaNumber(val)
	case float32:
		return formatFormulaNumber(float64(val))
	case int, int64:
		return fmt.Sprintf("%v", val)
	case bool:
		if val {
			return "TRUE"
		}
		return "FALSE"
	default:
		return fmt.Sprintf("%v", val)
	}
}

// formatFormulaNumber renders a float the way Excel converts numbers to
// text: normalized to 15 significant digits, so 0.1+0.2 becomes "0.3"
// instead of the shortest-round-trip form "0.30000000000000004".
func formatFormulaNumber(f float64) string {
	return strconv.FormatFloat(f, 'g', 15, 64)
}

// ---------------------------------------------------------------------------
// IF function
// ---------------------------------------------------------------------------

func ifFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 2 || len(args) > 3 {
		return nil, fmt.Errorf("formula: IF requires 2 or 3 arguments")
	}

	condition := strings.TrimSpace(args[0])
	trueVal := strings.TrimSpace(args[1])
	falseVal := ""
	if len(args) == 3 {
		falseVal = strings.TrimSpace(args[2])
	}

	// Evaluate condition
	condResult, err := evaluateCondition(condition, ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	if condResult {
		return evaluateValue(trueVal, ws)
	}
	if falseVal != "" {
		return evaluateValue(falseVal, ws)
	}
	return false, nil
}

// evaluateCondition evaluates a condition expression like "A1>10" or "TRUE".
// Comparisons are parsed by the expression parser, so operators inside
// string literals (C1="x>y") are never mistaken for the comparison itself.
func evaluateCondition(expr string, ws *Worksheet) (bool, error) {
	val, err := evaluateValue(strings.TrimSpace(expr), ws)
	if err != nil {
		return false, err
	}

	switch v := val.(type) {
	case bool:
		return v, nil
	case float64:
		return v != 0, nil
	case string:
		return strings.EqualFold(v, "TRUE"), nil
	default:
		if fe, ok := val.(ErrorValue); ok {
			return false, fe // error operands surface as Excel error values
		}
		return false, fmt.Errorf("cannot convert %v to boolean", val)
	}
}

// evaluateValue evaluates a value expression: a cell reference, number,
// quoted string, boolean literal, function call, or arithmetic expression.
func evaluateValue(expr string, ws *Worksheet) (interface{}, error) {
	expr = strings.TrimSpace(expr)

	// Check if it's a single quoted string literal ("" is an escaped quote).
	// Expressions like "a"&"b" also start and end with quotes but are not
	// literals, so verify the first literal spans the whole expression.
	if len(expr) >= 2 && expr[0] == '"' && isSingleQuotedLiteral(expr) {
		return unquoteFormulaString(expr), nil
	}

	// Check if it's a boolean literal
	upper := strings.ToUpper(expr)
	if upper == "TRUE" {
		return true, nil
	}
	if upper == "FALSE" {
		return false, nil
	}

	// Check if it's a number
	if f, err := strconv.ParseFloat(expr, 64); err == nil {
		return f, nil
	}

	// Without a worksheet only literals can be resolved.
	if ws == nil {
		return expr, nil // return as string if no worksheet
	}

	// Operators or parens mean a comparison, an arithmetic expression, or
	// a function call.
	if containsExpressionSyntax(expr) {
		p := &exprParser{src: expr, ws: ws}
		v, err := p.parseComparison()
		if err == nil {
			p.skipSpaces()
			if p.pos >= len(p.src) {
				return v, nil
			}
		} else {
			var cnf *CellNotFoundError
			if !errors.As(err, &cnf) {
				return nil, err // a genuine parse failure, not a missing cell
			}
		}
		// Not a valid expression; fall through to report a missing cell.
	}

	// Sheet-qualified cell reference ("Sheet2!A1", "'My Sheet'!B2").
	if sheet, rest, has := stripSheetPrefix(expr); has {
		target, err := lookupSheet(sheet, ws)
		if err != nil {
			return nil, err
		}
		return evaluateValue(rest, target)
	}

	// Table structured reference: a single-cell reference resolves to its
	// value; a multi-cell one has no scalar meaning (like a plain range).
	if sr, isRef, err := resolveStructuredRefArg(expr, ws); isRef {
		if err != nil {
			return nil, err
		}
		return structRefValue(sr, expr)
	}

	cell, err := ws.Cells().Get(expr)
	if err != nil {
		return nil, &CellNotFoundError{Ref: expr}
	}
	return cell.Value, nil
}

// isSingleQuotedLiteral reports whether s (starting with '"') is exactly one
// quoted string literal, honoring "" escapes.
func isSingleQuotedLiteral(s string) bool {
	for i := 1; i < len(s); i++ {
		if s[i] == '"' {
			if i+1 < len(s) && s[i+1] == '"' {
				i++
				continue
			}
			return i == len(s)-1
		}
	}
	return false
}

// unquoteFormulaString strips the surrounding quotes of a formula string
// literal and unescapes doubled quotes.
func unquoteFormulaString(s string) string {
	inner := s[1 : len(s)-1]
	if strings.Contains(inner, `""`) {
		return strings.ReplaceAll(inner, `""`, `"`)
	}
	return inner
}

// containsExpressionSyntax reports whether s contains an operator or paren
// outside a quoted string, i.e. whether it could be an arithmetic expression.
func containsExpressionSyntax(s string) bool {
	inQuote := false
	for i := 0; i < len(s); i++ {
		c := s[i]
		if inQuote {
			if c == '"' {
				if i+1 < len(s) && s[i+1] == '"' {
					i++
					continue
				}
				inQuote = false
			}
			continue
		}
		switch c {
		case '"':
			inQuote = true
		case '+', '-', '*', '/', '^', '&', '(', '<', '>', '=':
			return true
		}
	}
	return false
}

// ---------------------------------------------------------------------------
// Arithmetic expression parser (recursive descent)
//
// Grammar:
//   comparison = expression (('='|'<>'|'<='|'>='|'<'|'>') expression)?
//   expression = term (('+'|'-'|'&') term)*
//   term       = power (('*'|'/') power)*
//   power      = unary ('^' power)?          // right-associative
//   unary      = ('-'|'+') unary | primary
//   primary    = '(' comparison ')' | STRING | NUMBER | TRUE | FALSE
//              | FUNCNAME '(' args ')' | CELLREF
// ---------------------------------------------------------------------------

type exprParser struct {
	src string
	pos int
	ws  *Worksheet
}

func (p *exprParser) skipSpaces() {
	for p.pos < len(p.src) && (p.src[p.pos] == ' ' || p.src[p.pos] == '\t') {
		p.pos++
	}
}

// parseComparison parses an optional top-level comparison, e.g. "A1>5" or
// "1<>2", yielding a bool result consistent with IF conditions.
func (p *exprParser) parseComparison() (interface{}, error) {
	left, err := p.parseExpression()
	if err != nil {
		return nil, err
	}
	p.skipSpaces()
	op := p.comparisonOp()
	if op == "" {
		return left, nil
	}
	p.pos += len(op)
	right, err := p.parseExpression()
	if err != nil {
		return nil, err
	}
	if fe, ok := left.(ErrorValue); ok {
		return fe, nil
	}
	if fe, ok := right.(ErrorValue); ok {
		return fe, nil
	}
	return compareValues(left, right, op)
}

// comparisonOp reports the comparison operator at the current position
// without consuming it, preferring the two-character forms.
func (p *exprParser) comparisonOp() string {
	if p.pos+1 < len(p.src) {
		switch two := p.src[p.pos : p.pos+2]; two {
		case "<>", "<=", ">=", "==", "!=":
			return two
		}
	}
	if p.pos < len(p.src) {
		switch c := p.src[p.pos]; c {
		case '=', '<', '>':
			return p.src[p.pos : p.pos+1]
		}
	}
	return ""
}

func (p *exprParser) parseExpression() (interface{}, error) {
	left, err := p.parseTerm()
	if err != nil {
		return nil, err
	}
	for {
		p.skipSpaces()
		if p.pos >= len(p.src) {
			return left, nil
		}
		op := p.src[p.pos]
		if op != '+' && op != '-' && op != '&' {
			return left, nil
		}
		p.pos++
		right, err := p.parseTerm()
		if err != nil {
			return nil, err
		}
		if fe, ok := left.(ErrorValue); ok {
			return fe, nil // error values propagate through every operator
		}
		if fe, ok := right.(ErrorValue); ok {
			return fe, nil
		}
		if op == '&' {
			left = cellToString(left) + cellToString(right)
			continue
		}
		lf, lok := toFloat64(left)
		rf, rok := toFloat64(right)
		if !lok || !rok {
			return ErrValue, nil // Excel: arithmetic on text is #VALUE!
		}
		if op == '+' {
			left = numericResult(lf + rf)
		} else {
			left = numericResult(lf - rf)
		}
	}
}

func (p *exprParser) parseTerm() (interface{}, error) {
	left, err := p.parsePower()
	if err != nil {
		return nil, err
	}
	for {
		p.skipSpaces()
		if p.pos >= len(p.src) {
			return left, nil
		}
		op := p.src[p.pos]
		if op != '*' && op != '/' {
			return left, nil
		}
		p.pos++
		right, err := p.parsePower()
		if err != nil {
			return nil, err
		}
		if fe, ok := left.(ErrorValue); ok {
			return fe, nil
		}
		if fe, ok := right.(ErrorValue); ok {
			return fe, nil
		}
		lf, lok := toFloat64(left)
		rf, rok := toFloat64(right)
		if !lok || !rok {
			return ErrValue, nil
		}
		if op == '*' {
			left = numericResult(lf * rf)
		} else {
			if rf == 0 {
				left = ErrDiv0 // Excel: division by zero is the #DIV/0! value
				continue
			}
			left = numericResult(lf / rf)
		}
	}
}

func (p *exprParser) parsePower() (interface{}, error) {
	left, err := p.parseUnary()
	if err != nil {
		return nil, err
	}
	p.skipSpaces()
	if p.pos < len(p.src) && p.src[p.pos] == '^' {
		p.pos++
		right, err := p.parsePower() // right-associative
		if err != nil {
			return nil, err
		}
		if fe, ok := left.(ErrorValue); ok {
			return fe, nil
		}
		if fe, ok := right.(ErrorValue); ok {
			return fe, nil
		}
		lf, lok := toFloat64(left)
		rf, rok := toFloat64(right)
		if !lok || !rok {
			return ErrValue, nil
		}
		return numericResult(math.Pow(lf, rf)), nil
	}
	if fe, ok := left.(ErrorValue); ok {
		return fe, nil
	}
	return left, nil
}

// numericResult converts a computed float to an Excel value: NaN and ±Inf
// results are the #NUM! error value, everything else passes through.
func numericResult(f float64) interface{} {
	if math.IsNaN(f) || math.IsInf(f, 0) {
		return ErrNum
	}
	return f
}

func (p *exprParser) parseUnary() (interface{}, error) {
	p.skipSpaces()
	if p.pos < len(p.src) {
		if p.src[p.pos] == '-' {
			p.pos++
			v, err := p.parseUnary()
			if err != nil {
				return nil, err
			}
			if fe, ok := v.(ErrorValue); ok {
				return fe, nil
			}
			f, ok := toFloat64(v)
			if !ok {
				return ErrValue, nil
			}
			return numericResult(-f), nil
		}
		if p.src[p.pos] == '+' {
			p.pos++
			return p.parseUnary()
		}
	}
	return p.parsePrimary()
}

func (p *exprParser) parsePrimary() (interface{}, error) {
	p.skipSpaces()
	if p.pos >= len(p.src) {
		return nil, fmt.Errorf("formula: unexpected end of expression")
	}
	ch := p.src[p.pos]
	switch {
	case ch == '(':
		p.pos++
		v, err := p.parseComparison()
		if err != nil {
			return nil, err
		}
		p.skipSpaces()
		if p.pos >= len(p.src) || p.src[p.pos] != ')' {
			return nil, fmt.Errorf("formula: missing closing ')'")
		}
		p.pos++
		return v, nil
	case ch == '"':
		return p.parseQuotedString()
	case ch == '\'':
		return p.parseQuotedSheetRef()
	case isASCIIDigit(ch) || ch == '.':
		return p.parseNumber()
	case isASCIILetter(ch) || ch == '_':
		return p.parseIdentifier()
	}
	return nil, fmt.Errorf("formula: unexpected character %q", string(ch))
}

// parseQuotedSheetRef reads a quoted sheet name ("'My Sheet'!A1") at the
// current position and resolves the reference that follows it.
func (p *exprParser) parseQuotedSheetRef() (interface{}, error) {
	var b strings.Builder
	i := p.pos + 1
	for i < len(p.src) {
		if p.src[i] == '\'' {
			if i+1 < len(p.src) && p.src[i+1] == '\'' {
				b.WriteByte('\'')
				i += 2
				continue
			}
			break
		}
		b.WriteByte(p.src[i])
		i++
	}
	if i >= len(p.src) {
		return nil, fmt.Errorf("formula: unterminated quoted sheet name")
	}
	if i+1 >= len(p.src) || p.src[i+1] != '!' {
		return nil, fmt.Errorf("formula: expected ! after quoted sheet name %q", b.String())
	}
	p.pos = i + 2
	return p.parseSheetQualifiedRef(b.String())
}

func (p *exprParser) parseQuotedString() (interface{}, error) {
	var b strings.Builder
	p.pos++ // opening quote
	for p.pos < len(p.src) {
		c := p.src[p.pos]
		if c == '"' {
			if p.pos+1 < len(p.src) && p.src[p.pos+1] == '"' {
				b.WriteByte('"')
				p.pos += 2
				continue
			}
			p.pos++
			return b.String(), nil
		}
		b.WriteByte(c)
		p.pos++
	}
	return nil, fmt.Errorf("formula: unterminated string literal")
}

func (p *exprParser) parseNumber() (interface{}, error) {
	start := p.pos
	for p.pos < len(p.src) && (isASCIIDigit(p.src[p.pos]) || p.src[p.pos] == '.') {
		p.pos++
	}
	// Optional exponent, e.g. 1e5 or 2E-3.
	if p.pos < len(p.src) && (p.src[p.pos] == 'e' || p.src[p.pos] == 'E') {
		save := p.pos
		p.pos++
		if p.pos < len(p.src) && (p.src[p.pos] == '+' || p.src[p.pos] == '-') {
			p.pos++
		}
		if p.pos < len(p.src) && isASCIIDigit(p.src[p.pos]) {
			for p.pos < len(p.src) && isASCIIDigit(p.src[p.pos]) {
				p.pos++
			}
		} else {
			p.pos = save // not an exponent after all
		}
	}
	tok := p.src[start:p.pos]
	f, err := strconv.ParseFloat(tok, 64)
	if err != nil {
		return nil, fmt.Errorf("formula: invalid number %q", tok)
	}
	return f, nil
}

func (p *exprParser) parseIdentifier() (interface{}, error) {
	start := p.pos
	for p.pos < len(p.src) {
		c := p.src[p.pos]
		if isASCIILetter(c) || isASCIIDigit(c) || c == '_' || c == '.' {
			p.pos++
			continue
		}
		break
	}
	name := p.src[start:p.pos]

	// Function call: NAME followed by a balanced parenthesized group.
	p.skipSpaces()
	if p.pos < len(p.src) && p.src[p.pos] == '(' {
		end, ok := p.matchCallEnd(p.pos)
		if !ok {
			return nil, fmt.Errorf("formula: unbalanced parentheses in %s(", name)
		}
		call := p.src[start:end]
		p.pos = end
		return CalculateFormula(call, p.ws)
	}

	// Structured reference: TableName[...] directly after the name.
	if p.pos < len(p.src) && p.src[p.pos] == '[' {
		end, ok := matchBracketEnd(p.src, p.pos)
		if !ok {
			return nil, fmt.Errorf("formula: unbalanced brackets in %s[", name)
		}
		ref := p.src[start:end]
		p.pos = end
		sr, isRef, err := resolveStructuredRefArg(ref, p.ws)
		if err != nil {
			return nil, err
		}
		if !isRef {
			return nil, fmt.Errorf("formula: invalid table reference %q", ref)
		}
		return structRefValue(sr, ref)
	}

	switch strings.ToUpper(name) {
	case "TRUE":
		return true, nil
	case "FALSE":
		return false, nil
	}

	// Sheet-qualified reference: Name!ref.
	if p.pos < len(p.src) && p.src[p.pos] == '!' {
		p.pos++
		return p.parseSheetQualifiedRef(name)
	}

	// A range in arithmetic context has no numeric value.
	p.skipSpaces()
	if p.pos < len(p.src) && p.src[p.pos] == ':' {
		return nil, fmt.Errorf("formula: range starting at %s is not supported in this context", name)
	}

	cell, err := p.ws.Cells().Get(name)
	if err != nil {
		return nil, &CellNotFoundError{Ref: name}
	}
	return cell.Value, nil
}

// parseSheetQualifiedRef reads the cell reference following "SheetName!" (or
// "'Sheet Name'!") at the current position and resolves it against that
// sheet. Ranges are rejected — aggregation functions take them through
// resolveRange instead of the expression parser.
func (p *exprParser) parseSheetQualifiedRef(sheet string) (interface{}, error) {
	start := p.pos
	for p.pos < len(p.src) && (isASCIILetter(p.src[p.pos]) || isASCIIDigit(p.src[p.pos])) {
		p.pos++
	}
	ref := p.src[start:p.pos]
	if !isCellRefPattern(ref) {
		return nil, fmt.Errorf("formula: invalid cell reference %q after sheet %q", ref, sheet)
	}
	p.skipSpaces()
	if p.pos < len(p.src) && p.src[p.pos] == ':' {
		return nil, fmt.Errorf("formula: range starting at %s!%s is not supported in this context", sheet, ref)
	}
	target, err := lookupSheet(sheet, p.ws)
	if err != nil {
		return nil, err
	}
	cell, err := target.Cells().Get(ref)
	if err != nil {
		return nil, &CellNotFoundError{Ref: sheet + "!" + ref}
	}
	return cell.Value, nil
}

// matchCallEnd finds the index just past the ')' matching the '(' at open.
func (p *exprParser) matchCallEnd(open int) (int, bool) {
	depth := 0
	inQuote := false
	for i := open; i < len(p.src); i++ {
		c := p.src[i]
		if inQuote {
			if c == '"' {
				if i+1 < len(p.src) && p.src[i+1] == '"' {
					i++
					continue
				}
				inQuote = false
			}
			continue
		}
		switch c {
		case '"':
			inQuote = true
		case '(':
			depth++
		case ')':
			depth--
			if depth == 0 {
				return i + 1, true
			}
		}
	}
	return 0, false
}

func isASCIIDigit(c byte) bool  { return c >= '0' && c <= '9' }
func isASCIILetter(c byte) bool { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') }

// Excel's ordering across types: numbers sort below text, text below
// logical values, and logical values below error values.
const (
	rankNumber = iota
	rankText
	rankLogical
	rankError
)

// compareValues compares two values using the given operator, following
// Excel semantics: values of different types are ordered number < text <
// logical < error (so 100 < "99" is true), and text of the same rank
// compares case-insensitively.
func compareValues(left, right interface{}, op string) (bool, error) {
	switch op {
	case "=", "==", "<>", "!=", ">", "<", ">=", "<=":
	default:
		return false, fmt.Errorf("unknown operator: %s", op)
	}

	cmp := compareExcelValues(left, right)
	switch op {
	case "=", "==":
		return cmp == 0, nil
	case "<>", "!=":
		return cmp != 0, nil
	case ">":
		return cmp > 0, nil
	case "<":
		return cmp < 0, nil
	case ">=":
		return cmp >= 0, nil
	case "<=":
		return cmp <= 0, nil
	}
	return false, fmt.Errorf("unknown operator: %s", op)
}

// compareExcelValues orders two values the way Excel does, returning a
// negative number, zero, or a positive number as left sorts before, with,
// or after right. nil (an empty cell) compares as the number 0.
func compareExcelValues(left, right interface{}) int {
	l := classifyForCompare(left)
	r := classifyForCompare(right)
	if l.rank != r.rank {
		return l.rank - r.rank
	}
	switch l.rank {
	case rankNumber:
		switch {
		case l.num < r.num:
			return -1
		case l.num > r.num:
			return 1
		}
		return 0
	case rankText:
		return strings.Compare(strings.ToUpper(l.text), strings.ToUpper(r.text))
	case rankLogical:
		switch {
		case l.logical == r.logical:
			return 0
		case !l.logical:
			return -1
		}
		return 1
	default: // rankError
		return strings.Compare(l.text, r.text)
	}
}

// compareClass is a value reduced to the type class Excel compares it as.
type compareClass struct {
	rank    int
	num     float64
	text    string
	logical bool
}

func classifyForCompare(v interface{}) compareClass {
	switch val := v.(type) {
	case nil:
		return compareClass{rank: rankNumber}
	case ErrorValue:
		return compareClass{rank: rankError, text: string(val)}
	case bool:
		return compareClass{rank: rankLogical, logical: val}
	case string:
		return compareClass{rank: rankText, text: val}
	case float64:
		return compareClass{rank: rankNumber, num: val}
	case float32:
		return compareClass{rank: rankNumber, num: float64(val)}
	case int:
		return compareClass{rank: rankNumber, num: float64(val)}
	case int64:
		return compareClass{rank: rankNumber, num: float64(val)}
	default:
		if f, ok := toFloat64(v); ok {
			return compareClass{rank: rankNumber, num: f}
		}
		return compareClass{rank: rankText, text: fmt.Sprintf("%v", v)}
	}
}

func toFloat64(v interface{}) (float64, bool) {
	switch val := v.(type) {
	case float64:
		return val, true
	case float32:
		return float64(val), true
	case int:
		return float64(val), true
	case int64:
		return float64(val), true
	case string:
		if f, err := strconv.ParseFloat(val, 64); err == nil {
			return f, true
		}
		return 0, false
	case bool:
		if val {
			return 1, true
		}
		return 0, true
	default:
		return 0, false
	}
}

// ---------------------------------------------------------------------------
// COUNTIF function
// ---------------------------------------------------------------------------

func countIfFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, fmt.Errorf("formula: COUNTIF requires exactly 2 arguments")
	}

	rangeRef := strings.TrimSpace(args[0])
	criteria := normalizeCriteriaText(args[1])

	// Get all cells in range
	cells, err := resolveRangeRaw(rangeRef, ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	count := 0
	for _, cell := range cells {
		if matchesCriteria(cell.Value, criteria, ws) {
			count++
		}
	}

	return float64(count), nil
}

// matchesCriteria reports whether a value satisfies a COUNTIF criterion.
// The criterion may be a literal, a cell reference, a comparison such as
// ">5", or text carrying the * and ? wildcards with ~ as the escape
// character. Text compares case-insensitively, like Excel.
func matchesCriteria(value interface{}, criteria string, ws *Worksheet) bool {
	if op, rest, ok := splitCriteriaOperator(criteria); ok {
		criterion := resolveCriterionValue(rest, ws)
		if _, critIsText := criterion.(string); !critIsText {
			if cf, critIsNum := toFloat64(criterion); critIsNum {
				// A numeric criterion only compares against numeric-coercible
				// values; plain text never satisfies it, like in Excel.
				vf, valueIsNum := toFloat64(value)
				if !valueIsNum {
					return false
				}
				value, criterion = vf, cf
			}
		}
		result, err := compareValues(value, criterion, op)
		if err != nil {
			return false
		}
		return result
	}

	criterion := resolveCriterionValue(criteria, ws)
	if text, ok := criterion.(string); ok {
		if _, isErr := value.(ErrorValue); isErr {
			return false
		}
		return matchWildcard(text, cellToString(value))
	}
	// A numeric criterion also matches numeric-looking text, matching
	// COUNTIF's coercion in Excel.
	if cf, ok := toFloat64(criterion); ok {
		if vf, ok := toFloat64(value); ok {
			return vf == cf
		}
	}
	result, err := compareValues(value, criterion, "=")
	if err != nil {
		return false
	}
	return result
}

// splitCriteriaOperator strips a leading comparison operator from a COUNTIF
// criterion, e.g. ">5" becomes (">", "5").
func splitCriteriaOperator(criteria string) (op, rest string, ok bool) {
	for _, candidate := range []string{">=", "<=", "<>", "!=", "=", ">", "<"} {
		if strings.HasPrefix(criteria, candidate) {
			return candidate, strings.TrimSpace(criteria[len(candidate):]), true
		}
	}
	return "", criteria, false
}

// resolveCriterionValue evaluates a criterion operand: a literal, a cell
// reference, or an expression. Text that resolves to nothing (the common
// case for wildcard patterns) is returned unchanged.
func resolveCriterionValue(criteria string, ws *Worksheet) interface{} {
	criteria = strings.TrimSpace(criteria)
	if v, err := evaluateValue(criteria, ws); err == nil {
		return v
	}
	return criteria
}

// matchWildcard matches a COUNTIF text pattern case-insensitively: '*'
// matches any sequence, '?' matches a single character, and '~' escapes the
// character that follows it.
func matchWildcard(pattern, s string) bool {
	tokens := compileWildcard(strings.ToUpper(pattern))
	text := []rune(strings.ToUpper(s))

	ti, pi := 0, 0
	starTok, starText := -1, 0
	for ti < len(text) {
		if pi < len(tokens) {
			switch tok := tokens[pi]; {
			case tok.any:
				starTok, starText = pi, ti
				pi++
				continue
			case tok.anyOne || tok.r == text[ti]:
				pi++
				ti++
				continue
			}
		}
		if starTok < 0 {
			return false
		}
		starText++
		ti = starText
		pi = starTok + 1
	}
	for pi < len(tokens) && tokens[pi].any {
		pi++
	}
	return pi == len(tokens)
}

// wildcardToken is one compiled unit of a COUNTIF pattern.
type wildcardToken struct {
	any    bool // '*' — matches any sequence
	anyOne bool // '?' — matches exactly one character
	r      rune // literal to match when any and anyOne are false
}

// compileWildcard turns a pattern into tokens, honoring ~ escapes and
// collapsing consecutive '*' wildcards.
func compileWildcard(pattern string) []wildcardToken {
	runes := []rune(pattern)
	var tokens []wildcardToken
	for i := 0; i < len(runes); i++ {
		switch runes[i] {
		case '~':
			if i+1 < len(runes) {
				i++
			}
			tokens = append(tokens, wildcardToken{r: runes[i]})
		case '*':
			if n := len(tokens); n == 0 || !tokens[n-1].any {
				tokens = append(tokens, wildcardToken{any: true})
			}
		case '?':
			tokens = append(tokens, wildcardToken{anyOne: true})
		default:
			tokens = append(tokens, wildcardToken{r: runes[i]})
		}
	}
	return tokens
}

// ---------------------------------------------------------------------------
// VLOOKUP function
// ---------------------------------------------------------------------------

// vlookupFunc implements VLOOKUP(lookup_value, table, col_index,
// [range_lookup]). The table may be sheet-qualified. range_lookup defaults
// to TRUE (approximate match: the largest first-column value that is ≤ the
// lookup value, assuming ascending order); FALSE requests an exact match.
// Text compares case-insensitively and a miss yields the #N/A value.
func vlookupFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 3 || len(args) > 4 {
		return nil, fmt.Errorf("formula: VLOOKUP requires 3 or 4 arguments")
	}

	colIndexStr := strings.TrimSpace(args[2])
	colIndex, err := strconv.Atoi(colIndexStr)
	if err != nil {
		return nil, fmt.Errorf("formula: invalid column index: %s", colIndexStr)
	}
	if colIndex < 1 {
		return nil, fmt.Errorf("formula: column index must be >= 1")
	}

	lookupVal, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe, ok := lookupVal.(ErrorValue); ok {
		return fe, nil
	}

	target, sCol, sRow, eCol, eRow, err := resolveRangeBoundsArg(strings.TrimSpace(args[1]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if colIndex > eCol-sCol+1 {
		return nil, fmt.Errorf("formula: column index %d out of range", colIndex)
	}

	rangeLookup := true
	if len(args) == 4 {
		rv, err := evaluateValue(strings.TrimSpace(args[3]), ws)
		if err != nil {
			return nil, fmt.Errorf("formula: %w", err)
		}
		if fe, ok := rv.(ErrorValue); ok {
			return fe, nil
		}
		if b, ok := rv.(bool); ok {
			rangeLookup = b
		} else if f, ok := toFloat64(rv); ok {
			rangeLookup = f != 0
		} else {
			rangeLookup = !strings.EqualFold(fmt.Sprint(rv), "FALSE")
		}
	}

	// Scan the first column of the table in row order.
	matchRow := 0
	found := false
	for _, cell := range rangeCells(target, sCol, sRow, sCol, eRow) {
		_, row, err := parseRefStrict(cell.Ref)
		if err != nil {
			continue
		}
		if rangeLookup {
			le, err := compareValues(cell.Value, lookupVal, "<=")
			if err != nil {
				continue
			}
			if !le {
				break // sorted data: nothing further can match
			}
			matchRow, found = row, true // keep the largest value ≤ lookup
			continue
		}
		eq, err := compareValues(cell.Value, lookupVal, "=")
		if err != nil {
			continue
		}
		if eq {
			matchRow, found = row, true
			break
		}
	}
	if !found {
		return ErrNA, nil // Excel reports a miss as the #N/A value
	}

	targetRef := numToCol(sCol+colIndex-1) + strconv.Itoa(matchRow)
	targetCell, err := target.Cells().Get(targetRef)
	if err != nil {
		// An empty cell in the result column reads as 0, like in Excel.
		var cnf *CellNotFoundError
		if errors.As(err, &cnf) {
			return float64(0), nil
		}
		return nil, fmt.Errorf("formula: target cell %s not found", targetRef)
	}
	if targetCell.Value == nil {
		return float64(0), nil
	}
	return targetCell.Value, nil
}

// resolveRangeRaw returns the raw Cell objects in a range or structured
// reference (not just numeric values), in column-major order. Missing cells
// are skipped.
func resolveRangeRaw(rng string, ws *Worksheet) ([]*Cell, error) {
	if sr, isRef, err := resolveStructuredRefArg(rng, ws); isRef {
		if err != nil {
			return nil, err
		}
		return sr.cells, nil
	}
	target, rest, err := resolveSheetRef(rng, ws)
	if err != nil {
		return nil, err
	}
	sCol, sRow, eCol, eRow, err := rangeBounds(rest)
	if err != nil {
		return nil, err
	}
	return rangeCells(target, sCol, sRow, eCol, eRow), nil
}

// ---------------------------------------------------------------------------
// ROUND function
// ---------------------------------------------------------------------------

func roundFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, fmt.Errorf("formula: ROUND requires exactly 2 arguments")
	}

	numVal, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe, ok := numVal.(ErrorValue); ok {
		return fe, nil
	}

	decVal, err := evaluateValue(strings.TrimSpace(args[1]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe, ok := decVal.(ErrorValue); ok {
		return fe, nil
	}

	num, ok := toFloat64(numVal)
	if !ok {
		return nil, fmt.Errorf("formula: first argument must be numeric")
	}

	dec, ok := toFloat64(decVal)
	if !ok {
		return nil, fmt.Errorf("formula: second argument must be numeric")
	}

	return roundExcel(num, int(dec)), nil
}

// roundExcel rounds num to dec decimal places (negative dec rounds left of
// the decimal point) the way Excel does: the value is first normalized to
// 15 significant digits, then rounded half away from zero on its exact
// decimal representation — no binary multiply/divide, so ROUND(1.005, 2)
// is 1.01 rather than 1.
func roundExcel(num float64, dec int) interface{} {
	if math.IsNaN(num) || math.IsInf(num, 0) {
		return ErrNum
	}
	// Beyond float64 precision the decimal places carry no weight.
	if dec > 308 {
		return num
	}
	if dec < -308 {
		return float64(0)
	}

	r, ok := new(big.Rat).SetString(strconv.FormatFloat(num, 'g', 15, 64))
	if !ok {
		return ErrNum
	}
	scale := new(big.Rat).SetInt(new(big.Int).Exp(big.NewInt(10), big.NewInt(int64(absInt(dec))), nil))
	if dec < 0 {
		r.Quo(r, scale)
	} else {
		r.Mul(r, scale)
	}

	rounded := new(big.Rat).SetInt(roundHalfAwayFromZero(r))
	if dec < 0 {
		rounded.Mul(rounded, scale)
	} else {
		rounded.Quo(rounded, scale)
	}
	f, _ := rounded.Float64()
	return numericResult(f)
}

// roundHalfAwayFromZero rounds a rational to the nearest integer, resolving
// exact halves away from zero.
func roundHalfAwayFromZero(r *big.Rat) *big.Int {
	num := new(big.Int).Set(r.Num()) // Num/Denom share storage with r
	den := r.Denom()                 // den > 0
	neg := num.Sign() < 0
	if neg {
		num.Neg(num)
	}
	// floor(num/den + 1/2) == (2*num + den) / (2*den) for positive num
	q := new(big.Int).Lsh(num, 1)
	q.Add(q, den)
	q.Quo(q, new(big.Int).Lsh(den, 1))
	if neg {
		q.Neg(q)
	}
	return q
}

func absInt(x int) int {
	if x < 0 {
		return -x
	}
	return x
}

// ---------------------------------------------------------------------------
// ABS function
// ---------------------------------------------------------------------------

func absFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, fmt.Errorf("formula: ABS requires exactly 1 argument")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	num, ok := toFloat64(val)
	if !ok {
		return nil, fmt.Errorf("formula: argument must be numeric")
	}

	return math.Abs(num), nil
}

// ---------------------------------------------------------------------------
// POWER function
// ---------------------------------------------------------------------------

func powerFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, fmt.Errorf("formula: POWER requires exactly 2 arguments")
	}

	baseVal, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	expVal, err := evaluateValue(strings.TrimSpace(args[1]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	if fe, ok := baseVal.(ErrorValue); ok {
		return fe, nil
	}
	if fe, ok := expVal.(ErrorValue); ok {
		return fe, nil
	}
	base, ok := toFloat64(baseVal)
	if !ok {
		return nil, fmt.Errorf("formula: first argument must be numeric")
	}

	exp, ok := toFloat64(expVal)
	if !ok {
		return nil, fmt.Errorf("formula: second argument must be numeric")
	}

	return numericResult(math.Pow(base, exp)), nil
}

// ---------------------------------------------------------------------------
// SQRT function
// ---------------------------------------------------------------------------

func sqrtFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, fmt.Errorf("formula: SQRT requires exactly 1 argument")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	if fe, ok := val.(ErrorValue); ok {
		return fe, nil
	}
	num, ok := toFloat64(val)
	if !ok {
		return nil, fmt.Errorf("formula: argument must be numeric")
	}

	if num < 0 {
		return ErrNum, nil // Excel: SQRT of a negative number is #NUM!
	}

	return math.Sqrt(num), nil
}

// ---------------------------------------------------------------------------
// LEN function
// ---------------------------------------------------------------------------

func lenFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, fmt.Errorf("formula: LEN requires exactly 1 argument")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	text := fmt.Sprintf("%v", val)
	return float64(utf8.RuneCountInString(text)), nil
}

// ---------------------------------------------------------------------------
// LEFT function
// ---------------------------------------------------------------------------

func leftFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, fmt.Errorf("formula: LEFT requires exactly 2 arguments")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	numCharsVal, err := evaluateValue(strings.TrimSpace(args[1]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	text := fmt.Sprintf("%v", val)
	numChars, ok := toFloat64(numCharsVal)
	if !ok {
		return nil, fmt.Errorf("formula: second argument must be numeric")
	}

	runes := []rune(text)
	n := int(numChars)
	if n < 0 {
		return nil, fmt.Errorf("formula: number of characters cannot be negative")
	}
	if n > len(runes) {
		n = len(runes)
	}

	return string(runes[:n]), nil
}

// ---------------------------------------------------------------------------
// RIGHT function
// ---------------------------------------------------------------------------

func rightFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, fmt.Errorf("formula: RIGHT requires exactly 2 arguments")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	numCharsVal, err := evaluateValue(strings.TrimSpace(args[1]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	text := fmt.Sprintf("%v", val)
	numChars, ok := toFloat64(numCharsVal)
	if !ok {
		return nil, fmt.Errorf("formula: second argument must be numeric")
	}

	runes := []rune(text)
	n := int(numChars)
	if n < 0 {
		return nil, fmt.Errorf("formula: number of characters cannot be negative")
	}
	if n > len(runes) {
		n = len(runes)
	}

	return string(runes[len(runes)-n:]), nil
}

// ---------------------------------------------------------------------------
// MID function
// ---------------------------------------------------------------------------

func midFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 3 {
		return nil, fmt.Errorf("formula: MID requires exactly 3 arguments")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	startVal, err := evaluateValue(strings.TrimSpace(args[1]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	numCharsVal, err := evaluateValue(strings.TrimSpace(args[2]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	text := fmt.Sprintf("%v", val)
	startPos, ok := toFloat64(startVal)
	if !ok {
		return nil, fmt.Errorf("formula: second argument must be numeric")
	}
	numChars, ok := toFloat64(numCharsVal)
	if !ok {
		return nil, fmt.Errorf("formula: third argument must be numeric")
	}

	start := int(startPos) // 1-based
	n := int(numChars)

	if start < 1 {
		return nil, fmt.Errorf("formula: start position must be >= 1")
	}
	if n < 0 {
		return nil, fmt.Errorf("formula: number of characters cannot be negative")
	}

	runes := []rune(text)
	if start-1 >= len(runes) {
		return "", nil
	}
	end := start - 1 + n
	if end > len(runes) {
		end = len(runes)
	}

	return string(runes[start-1 : end]), nil
}

// ---------------------------------------------------------------------------
// UPPER function
// ---------------------------------------------------------------------------

func upperFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, fmt.Errorf("formula: UPPER requires exactly 1 argument")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	return strings.ToUpper(fmt.Sprintf("%v", val)), nil
}

// ---------------------------------------------------------------------------
// LOWER function
// ---------------------------------------------------------------------------

func lowerFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, fmt.Errorf("formula: LOWER requires exactly 1 argument")
	}

	val, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}

	return strings.ToLower(fmt.Sprintf("%v", val)), nil
}

// ---------------------------------------------------------------------------
// AND function
// ---------------------------------------------------------------------------

func andFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 1 {
		return nil, fmt.Errorf("formula: AND requires at least 1 argument")
	}

	for _, arg := range args {
		result, err := evaluateCondition(strings.TrimSpace(arg), ws)
		if err != nil {
			return nil, fmt.Errorf("formula: %w", err)
		}
		if !result {
			return false, nil
		}
	}
	return true, nil
}

// ---------------------------------------------------------------------------
// OR function
// ---------------------------------------------------------------------------

func orFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 1 {
		return nil, fmt.Errorf("formula: OR requires at least 1 argument")
	}

	for _, arg := range args {
		result, err := evaluateCondition(strings.TrimSpace(arg), ws)
		if err != nil {
			return nil, fmt.Errorf("formula: %w", err)
		}
		if result {
			return true, nil
		}
	}
	return false, nil
}

// ---------------------------------------------------------------------------
// NOT function
// ---------------------------------------------------------------------------

func notFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, fmt.Errorf("formula: NOT requires exactly 1 argument")
	}

	result, err := evaluateCondition(strings.TrimSpace(args[0]), ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	return !result, nil
}
