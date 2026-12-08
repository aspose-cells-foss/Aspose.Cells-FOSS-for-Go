package cells_foss

import "fmt"

// DataValidationType enumerates the kinds of data validation rules supported
// by Excel. The string values match the OOXML ST_DataValidationType names.
const (
	DataValidationTypeNone       = "none"
	DataValidationTypeWhole      = "whole"
	DataValidationTypeDecimal    = "decimal"
	DataValidationTypeList       = "list"
	DataValidationTypeDate       = "date"
	DataValidationTypeTime       = "time"
	DataValidationTypeTextLength = "textLength"
	DataValidationTypeCustom     = "custom"
)

// DataValidationOperator enumerates the comparison operators for
// value-comparing validation types (whole, decimal, date, time, textLength).
// The string values match the OOXML ST_DataValidationOperator names. The
// empty string means "between" — the schema default, which Excel omits from
// the file.
const (
	DataValidationOpBetween            = "between"
	DataValidationOpNotBetween         = "notBetween"
	DataValidationOpEqual              = "equal"
	DataValidationOpNotEqual           = "notEqual"
	DataValidationOpLessThan           = "lessThan"
	DataValidationOpLessThanOrEqual    = "lessThanOrEqual"
	DataValidationOpGreaterThan        = "greaterThan"
	DataValidationOpGreaterThanOrEqual = "greaterThanOrEqual"
)

// validDataValidationOperators is the operator set AddDataValidation accepts.
var validDataValidationOperators = map[string]bool{
	DataValidationOpBetween:            true,
	DataValidationOpNotBetween:         true,
	DataValidationOpEqual:              true,
	DataValidationOpNotEqual:           true,
	DataValidationOpLessThan:           true,
	DataValidationOpLessThanOrEqual:    true,
	DataValidationOpGreaterThan:        true,
	DataValidationOpGreaterThanOrEqual: true,
}

// Error style constants for data validation alerts.
const (
	ErrorStyleStop        = "stop"
	ErrorStyleWarning     = "warning"
	ErrorStyleInformation = "information"
)

// DataValidation represents a single data-validation rule applied to a range
// of cells on a worksheet.
type DataValidation struct {
	// Type is the validation type (e.g. "list", "whole", "decimal").
	Type string

	// Operator is the comparison applied by value-comparing types (whole,
	// decimal, date, time, textLength): one of the DataValidationOp*
	// constants. Empty means "between" (the schema default). Ignored by
	// list and custom validations.
	Operator string

	// Ref is the A1-style range (or space-separated list of ranges) this
	// validation rule applies to, e.g. "A1:A10".
	Ref string

	// Formula1 is the primary formula or value used by the validation rule.
	// For list validations this can be a range reference ("$A$1:$A$10") or
	// a double-quoted comma-separated list (`"Yes,No"`).
	Formula1 string

	// Formula2 is the secondary formula (used for "between" / "notBetween").
	Formula2 string

	// AllowBlank controls whether empty cells pass validation.
	AllowBlank bool

	// ShowErrorMessage controls whether an error alert is shown on invalid input.
	ShowErrorMessage bool

	// ErrorTitle is the caption of the error dialog.
	ErrorTitle string

	// ErrorMessage is the body text of the error dialog.
	ErrorMessage string

	// ErrorStyle controls the severity of the validation alert:
	// "stop", "warning", or "information".
	ErrorStyle string

	// ShowInputMessage controls whether an input prompt is shown when a
	// cell in the range has focus.
	ShowInputMessage bool

	// PromptTitle is the caption of the input prompt.
	PromptTitle string

	// Prompt is the body text of the input prompt.
	Prompt string

	// ShowDropDown mirrors the OOXML showDropDown attribute, whose meaning
	// is inverted by the spec: true SUPPRESSES the in-cell dropdown arrow
	// for list validations.
	ShowDropDown bool

	// IMEMode controls the East-Asian input-method editor mode while a cell
	// in the range has focus (e.g. "hierarchical"); empty omits the
	// attribute.
	IMEMode string
}

// validDataValidationTypes enumerates the legal ST_DataValidationType
// values. An empty Type was previously written as type="" — not a legal
// enumeration value.
var validDataValidationTypes = map[string]bool{
	DataValidationTypeNone:       true,
	DataValidationTypeWhole:      true,
	DataValidationTypeDecimal:    true,
	DataValidationTypeList:       true,
	DataValidationTypeDate:       true,
	DataValidationTypeTime:       true,
	DataValidationTypeTextLength: true,
	DataValidationTypeCustom:     true,
}

// AddDataValidation appends a data-validation rule to the worksheet.  The
// ref parameter (e.g. "A1:A10") is stored on the DataValidation so it can
// be serialised as the sqref attribute.
//
//	dv := &DataValidation{
//	    Type:     cells_foss.DataValidationTypeList,
//	    Formula1: `"Yes,No"`,
//	}
//	ws.AddDataValidation("A2:A10", dv)
func (ws *Worksheet) AddDataValidation(ref string, dv *DataValidation) error {
	if dv == nil {
		return fmt.Errorf("cells_foss: DataValidation is nil")
	}
	if ref == "" {
		return fmt.Errorf("cells_foss: DataValidation ref is empty")
	}
	if !validDataValidationTypes[dv.Type] {
		return fmt.Errorf("cells_foss: invalid DataValidation type %q", dv.Type)
	}
	if dv.Operator != "" && !validDataValidationOperators[dv.Operator] {
		return fmt.Errorf("cells_foss: invalid DataValidation operator %q", dv.Operator)
	}
	dv.Ref = ref
	ws.DataValidations = append(ws.DataValidations, dv)
	ws.Modified = true
	if ws.cells != nil && ws.cells.wb != nil {
		ws.cells.wb.Modified = true
	}
	return nil
}

// RemoveDataValidation removes the first data-validation rule whose Ref
// exactly matches the given ref string.  An error is returned when no
// matching rule is found.
func (ws *Worksheet) RemoveDataValidation(ref string) error {
	for i, dv := range ws.DataValidations {
		if dv.Ref == ref {
			ws.DataValidations = append(ws.DataValidations[:i], ws.DataValidations[i+1:]...)
			ws.Modified = true
			if ws.cells != nil && ws.cells.wb != nil {
				ws.cells.wb.Modified = true
			}
			return nil
		}
	}
	return fmt.Errorf("cells_foss: no DataValidation found for ref %q", ref)
}
