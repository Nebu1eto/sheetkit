Form Controls
=============

Insert form controls into worksheets. SheetKit writes worksheet control
metadata and control-property parts with a VML (Vector Markup Language)
fallback, supporting buttons, check boxes, option buttons, spin buttons, scroll
bars, group boxes, and labels.


Supported control types
-----------------------

SheetKit supports 7 form control types. Type strings in TypeScript (and
`FormControlType::parse` in Rust) are matched case-insensitively.

| Type String    | Rust Enum                       | Description           |
| -------------- | ------------------------------- | --------------------- |
| `button`       | `FormControlType::Button`       | Command button        |
| `checkbox`     | `FormControlType::CheckBox`     | Check box             |
| `optionButton` | `FormControlType::OptionButton` | Option (radio) button |
| `spinButton`   | `FormControlType::SpinButton`   | Spin button           |
| `scrollBar`    | `FormControlType::ScrollBar`    | Scroll bar            |
| `groupBox`     | `FormControlType::GroupBox`     | Group box             |
| `label`        | `FormControlType::Label`        | Label                 |

Accepted aliases include `"check_box"` and `"check"` for `"checkbox"`,
`"option_button"`, `"radio"`, `"radioButton"`, and `"radio_button"` for
`"optionButton"`, `"spin_button"`, `"spin"`, and `"spinner"` for
`"spinButton"`, `"scroll_bar"` and `"scroll"` for `"scrollBar"`, and
`"group_box"` and `"group"` for `"groupBox"`.


Form control operations
-----------------------

### `add_form_control(sheet, config)` / `addFormControl(sheet, config)`

Add a form control anchored at `cell` to a worksheet. In Rust,
`FormControlConfig` provides convenience constructors `button`, `checkbox`,
`spin_button`, and `scroll_bar`.

The following table lists the parameters for `add_form_control` and
`addFormControl`.

| Parameter (Rust / TS) | Rust Type           | TS Type               | Description                                                 |
| --------------------- | ------------------- | --------------------- | ----------------------------------------------------------- |
| `sheet`               | `&str`              | `string`              | Target worksheet name                                       |
| `config`              | `FormControlConfig` | `JsFormControlConfig` | Control type, anchor cell, dimensions, and behavior options |

Add a button, checkbox with a linked cell, spin button, and scroll bar in Rust.

~~~~ rust
use sheetkit::{FormControlConfig, Workbook};

let mut wb = Workbook::new();

// Button
let config = FormControlConfig::button("B2", "Click Me");
wb.add_form_control("Sheet1", config)?;

// Checkbox with cell link
let mut config = FormControlConfig::checkbox("B4", "Enable Feature");
config.cell_link = Some("$D$4".to_string());
config.checked = Some(true);
wb.add_form_control("Sheet1", config)?;

// Spin button
let config = FormControlConfig::spin_button("E2", 0, 100);
wb.add_form_control("Sheet1", config)?;

// Scroll bar
let config = FormControlConfig::scroll_bar("F2", 0, 200);
wb.add_form_control("Sheet1", config)?;
~~~~

Add the same form controls in TypeScript.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Button
wb.addFormControl("Sheet1", {
    controlType: "button",
    cell: "B2",
    text: "Click Me",
});

// Checkbox with cell link
wb.addFormControl("Sheet1", {
    controlType: "checkbox",
    cell: "B4",
    text: "Enable Feature",
    cellLink: "$D$4",
    checked: true,
});

// Spin button
wb.addFormControl("Sheet1", {
    controlType: "spinButton",
    cell: "E2",
    minValue: 0,
    maxValue: 100,
    increment: 5,
    currentValue: 50,
});

// Scroll bar
wb.addFormControl("Sheet1", {
    controlType: "scrollBar",
    cell: "F2",
    minValue: 0,
    maxValue: 200,
    pageIncrement: 10,
});
~~~~

Returns `SheetNotFound` if `sheet` does not exist and `InvalidCellReference` if
`cell` or `cell_link` is invalid. Returns `InvalidArgument` if `controlType` is
unknown, `text` or `macro_name` contains invalid XML 1.0 characters, `width` or
`height` is non-positive, non-finite, or exceeds worksheet bounds, `min_value`
exceeds `max_value`, any numeric bound or increment exceeds Excel's limit of
`30000`, or `increment` / `page_increment` is `0`.

### `get_form_controls(sheet)` / `getFormControls(sheet)`

Retrieve all form controls on `sheet`. Returns `Vec<FormControlInfo>` in Rust
and `JsFormControlInfo[]` in TypeScript.

The following table lists the parameters for `get_form_controls` and
`getFormControls`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description           |
| --------------------- | --------- | -------- | --------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name |

List all form controls on `Sheet1` in Rust.

~~~~ rust
let controls = wb.get_form_controls("Sheet1")?;
for ctrl in &controls {
    println!("{:?}: {}", ctrl.control_type, ctrl.cell);
}
~~~~

List all form controls on `Sheet1` in TypeScript.

~~~~ typescript
const controls = wb.getFormControls("Sheet1");
for (const ctrl of controls) {
    console.log(`${ctrl.controlType}: ${ctrl.cell}`);
}
~~~~

Returns `SheetNotFound` if `sheet` does not exist.

### `delete_form_control(sheet, index)` / `deleteFormControl(sheet, index)`

Delete a form control by its 0-based index in the worksheet's control list.
Other controls and notes on the sheet stay as they are.

The following table lists the parameters for `delete_form_control` and
`deleteFormControl`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description                            |
| --------------------- | --------- | -------- | -------------------------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name                  |
| `index`               | `usize`   | `number` | 0-based index of the control to remove |

Delete the first form control on `Sheet1` in Rust.

~~~~ rust
wb.delete_form_control("Sheet1", 0)?;
~~~~

Delete the first form control on `Sheet1` in TypeScript.

~~~~ typescript
wb.deleteFormControl("Sheet1", 0);
~~~~

Returns `SheetNotFound` if `sheet` does not exist, or `InvalidArgument` if
`index` is out of range (greater than or equal to the number of controls on
`sheet`, or negative or non-integer in TypeScript).


Configuration and return types
------------------------------

### `FormControlConfig`

The `FormControlConfig` struct (`JsFormControlConfig` in TypeScript) configures
a form control to insert on a worksheet.

| Field (Rust / TS)                  | Rust Type         | TS Type    | Description                                                                                   |
| ---------------------------------- | ----------------- | ---------- | --------------------------------------------------------------------------------------------- |
| `control_type` / `controlType`     | `FormControlType` | `string`   | Control type (required; see [Supported control types](#supported-control-types))              |
| `cell`                             | `String`          | `string`   | Top-left anchor cell, such as `"B2"` (required)                                               |
| `width`                            | `Option<f64>`     | `number?`  | Width in points (optional; auto-sized per control type)                                       |
| `height`                           | `Option<f64>`     | `number?`  | Height in points (optional; auto-sized per control type)                                      |
| `text`                             | `Option<String>`  | `string?`  | Display text for Button, CheckBox, OptionButton, GroupBox, and Label (optional)               |
| `macro_name` / `macroName`         | `Option<String>`  | `string?`  | VBA macro name for Button controls (optional)                                                 |
| `cell_link` / `cellLink`           | `Option<String>`  | `string?`  | Linked cell for value binding on CheckBox, OptionButton, SpinButton, and ScrollBar (optional) |
| `checked`                          | `Option<bool>`    | `boolean?` | Initial checked state for CheckBox and OptionButton (optional)                                |
| `min_value` / `minValue`           | `Option<u32>`     | `number?`  | Minimum value from `0` to `30000` for SpinButton and ScrollBar (optional)                     |
| `max_value` / `maxValue`           | `Option<u32>`     | `number?`  | Maximum value from `0` to `30000` for SpinButton and ScrollBar (optional)                     |
| `increment`                        | `Option<u32>`     | `number?`  | Step increment from `1` to `30000` for SpinButton and ScrollBar (optional)                    |
| `page_increment` / `pageIncrement` | `Option<u32>`     | `number?`  | Page increment from `1` to `30000` for ScrollBar (optional)                                   |
| `current_value` / `currentValue`   | `Option<u32>`     | `number?`  | Current value for SpinButton and ScrollBar (optional)                                         |
| `three_d` / `threeD`               | `Option<bool>`    | `boolean?` | Enable 3D shading (optional; defaults to `true`)                                              |

### `FormControlInfo`

The `FormControlInfo` struct (`JsFormControlInfo` in TypeScript) describes a
form control returned by `get_form_controls` or `getFormControls`.

| Field (Rust / TS)                  | Rust Type         | TS Type    | Description           |
| ---------------------------------- | ----------------- | ---------- | --------------------- |
| `control_type` / `controlType`     | `FormControlType` | `string`   | Control type          |
| `cell`                             | `String`          | `string`   | Anchor cell reference |
| `text`                             | `Option<String>`  | `string?`  | Display text          |
| `macro_name` / `macroName`         | `Option<String>`  | `string?`  | VBA macro name        |
| `cell_link` / `cellLink`           | `Option<String>`  | `string?`  | Linked cell reference |
| `checked`                          | `Option<bool>`    | `boolean?` | Checked state         |
| `current_value` / `currentValue`   | `Option<u32>`     | `number?`  | Current value         |
| `min_value` / `minValue`           | `Option<u32>`     | `number?`  | Minimum value         |
| `max_value` / `maxValue`           | `Option<u32>`     | `number?`  | Maximum value         |
| `increment`                        | `Option<u32>`     | `number?`  | Step increment        |
| `page_increment` / `pageIncrement` | `Option<u32>`     | `number?`  | Page increment        |


Behavior notes
--------------

Form controls use worksheet control metadata and `xl/ctrlProps/` parts paired
with a VML fallback (`xl/drawings/vmlDrawingN.vml`) rather than DrawingML.

 -  Form controls can coexist with comments on the same worksheet; SheetKit
    merges both into a single VML file when needed.
 -  Form controls can also coexist with charts, images, and shapes on the same
    worksheet.
 -  The `cell_link` (`cellLink` in TypeScript) field binds a control's value to
    a worksheet cell: `TRUE`/`FALSE` for check boxes and option buttons, or the
    numeric value for spin buttons and scroll bars.
 -  Adding or deleting a control leaves the others unchanged, including kinds
    that SheetKit cannot create, such as drop-downs, list boxes, and ActiveX
    controls.
 -  Row and column edits move a control together with its linked cell and list
    range, and renaming a sheet updates them. When the linked cell is deleted,
    the link becomes `#REF!`.
 -  Button controls use `macro_name` (`macroName` in TypeScript) to associate a
    VBA macro.
 -  When `width` or `height` is omitted, default dimensions for each control
    type are applied automatically.
