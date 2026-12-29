// Read the retained fragments rather than get_conditional_formats(): grouping
// by sqref would lose the sheet-wide priority and skip unknown rule types.

///|
priv enum CellTest {
  Equal(Double)
  NotEqual(Double)
  Less(Double)
  LessEqual(Double)
  Greater(Double)
  GreaterEqual(Double)
  Between(Double, Double)
  NotBetween(Double, Double)
  // An unsupported stop rule might match. Do not claim a lower rule wins.
  Barrier
}

///|
fn CellTest::matches(self : CellTest, value : Double) -> Bool {
  match self {
    Equal(x) => value == x
    NotEqual(x) => value != x
    Less(x) => value < x
    LessEqual(x) => value <= x
    Greater(x) => value > x
    GreaterEqual(x) => value >= x
    Between(x, y) => value >= x && value <= y
    NotBetween(x, y) => value < x || value > y
    Barrier => true
  }
}

///|
// Only literal, finite decimal operands. Never run workbook-supplied formulas.
fn cf_number(raw : String) -> Double? {
  let text = raw.trim()
  guard text.length() > 0 && text.length() <= 128 else { return None }
  for c in text {
    match c {
      '0'..<='9' | '.' | '+' | '-' | 'e' | 'E' => ()
      _ => return None
    }
  }
  let value = @string.parse_double(text) catch { _ => return None }
  if value.is_nan() || value.is_inf() {
    None
  } else {
    Some(value)
  }
}

///|
fn cell_test(op : String, operands : ArrayView[String]) -> CellTest? {
  match operands {
    [raw] => {
      guard cf_number(raw) is Some(x) else { return None }
      match op {
        "equal" => Some(Equal(x))
        "notEqual" => Some(NotEqual(x))
        "lessThan" => Some(Less(x))
        "lessThanOrEqual" => Some(LessEqual(x))
        "greaterThan" => Some(Greater(x))
        "greaterThanOrEqual" => Some(GreaterEqual(x))
        _ => None
      }
    }
    [first, last] => {
      guard cf_number(first) is Some(x) && cf_number(last) is Some(y) && x <= y else {
        return None
      }
      match op {
        "between" => Some(Between(x, y))
        "notBetween" => Some(NotBetween(x, y))
        _ => None
      }
    }
    _ => None
  }
}

///|
priv struct CfArea {
  left : Int32
  top : Int32
  right : Int32
  bottom : Int32
}

///|
priv struct CfRule {
  priority : Int32
  stop : Bool
  condition : CellTest
  style : CfStyle
  areas : Array[CfArea]
}

///|
priv suberror CfFailure {
  InvalidRules
  InvalidPriority
  InvalidRange
  BudgetExceeded
}

///|
// Always clip before computing an area. A whole sheet is larger than Int32.
fn cf_areas(
  sqref : String,
  rows : Int32,
  cols : Int32,
) -> Array[CfArea] raise CfFailure {
  let areas = []
  let mut found = false
  for token in sqref.split(" ") {
    if token.is_empty() {
      continue
    }
    found = true
    let range = @inspect.parse_range_unbounded(token.to_owned()) catch {
      _ => raise InvalidRange
    }
    if range.col_lo <= cols && range.row_lo <= rows {
      areas.push({
        left: range.col_lo,
        top: range.row_lo,
        right: range.col_hi.min(cols),
        bottom: range.row_hi.min(rows),
      })
    }
  }
  if !found {
    raise InvalidRange
  }
  areas
}

///|
fn cf_attr(attrs : ArrayView[(@xml.QName, String)], key : String) -> String? {
  for (name, value) in attrs {
    if name.uri == "" && name.local_name == key {
      return Some(value)
    }
  }
  None
}

///|
// Consume exactly one cfRule body, including unsupported nested content.
// Only direct <formula> children can supply operands.
fn cf_operands(reader : @xml.XmlReader, uri : String) -> Array[String]? raise {
  let operands = []
  let mut depth = 0
  let mut simple = true
  let mut text = StringBuilder()
  while true {
    match reader.next() {
      Some(StartElement(name, _)) => {
        depth += 1
        if depth != 1 ||
          name.uri != uri ||
          name.local_name != "formula" ||
          operands.length() >= 2 {
          simple = false
        }
        text = StringBuilder()
      }
      Some(Text(value)) | Some(CData(value)) =>
        if depth == 1 {
          text.write_string(value)
        } else if !value.trim().is_empty() {
          simple = false
        }
      Some(EndElement(_)) => {
        if depth == 0 {
          break
        }
        if simple {
          operands.push(text.to_string())
        }
        depth -= 1
      }
      None => raise InvalidRules
    }
  }
  if simple {
    Some(operands)
  } else {
    None
  }
}

///|
fn cf_read_group(
  book : @xlsx.Workbook,
  xml : String,
  rows : Int32,
  cols : Int32,
  rules : Array[CfRule],
  issues : CfIssues,
) -> Unit raise {
  let reader = @xml.XmlReader::new(xml)
  guard reader.next() is Some(StartElement(root, attrs)) &&
    root.local_name == "conditionalFormatting" &&
    root.uri
    is (""
    | "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    | "http://purl.oclc.org/ooxml/spreadsheetml/main") else {
    raise InvalidRules
  }
  let areas = cf_areas(cf_attr(attrs, "sqref").unwrap_or(""), rows, cols)
  if areas.is_empty() {
    return
  }
  while true {
    match reader.next() {
      Some(EndElement(_)) => break
      Some(Text(s)) if s.trim().is_empty() => continue
      Some(StartElement(name, attrs)) if name.uri == root.uri &&
        name.local_name == "cfRule" => {
        if rules.length() >= 4096 {
          raise BudgetExceeded
        }
        let priority = @string.parse_int(
          cf_attr(attrs, "priority").unwrap_or(""),
          radix=10,
        ) catch {
          _ => raise InvalidPriority
        }
        if priority <= 0 {
          raise InvalidPriority
        }
        let stop = match cf_attr(attrs, "stopIfTrue") {
          Some("true" | "1") => true
          Some("false" | "0") | None => false
          _ => raise InvalidRules
        }
        let operands = cf_operands(reader, root.uri)
        let predicate = if cf_attr(attrs, "type") == Some("cellIs") {
          let predicate = operands.bind(values => {
            cell_test(cf_attr(attrs, "operator").unwrap_or(""), values)
          })
          if predicate is None {
            issues.add("unsupported-condition", priority)
          }
          predicate
        } else {
          issues.add("unsupported-rule", priority)
          None
        }
        if predicate is None && !stop {
          continue
        }
        let style = if predicate is None {
          issues.add("uncertain-stop", priority)
          CfStyle::empty()
        } else {
          cf_style(book, cf_attr(attrs, "dxfId"), priority, issues)
        }
        rules.push({
          priority,
          stop,
          condition: predicate.unwrap_or(Barrier),
          style,
          areas,
        })
      }
      _ => raise InvalidRules
    }
  }
  if reader.next() is Some(_) {
    raise InvalidRules
  }
}

///|
// The existing render window bounds the number of cells, but not how many
// rules cover them. Bound both the retained XML and the clipped intersections.
fn cf_index(
  book : @xlsx.Workbook,
  groups : ArrayView[String],
  rows : Int32,
  cols : Int32,
  issues : CfIssues,
) -> Array[Array[CfRule]?] raise {
  if groups.is_empty() || rows <= 0 || cols <= 0 {
    return []
  }
  let rules = []
  let mut source_left = 1_048_576
  for xml in groups {
    if xml.length() > source_left {
      raise BudgetExceeded
    }
    source_left -= xml.length()
    cf_read_group(book, xml, rows, cols, rules, issues)
  }
  if rules.is_empty() {
    return []
  }
  rules.sort_by((a, b) => a.priority.compare(b.priority))
  let cells : Array[Array[CfRule]?] = Array::make(rows * cols, None)
  let mut work_left = 1_048_576
  let mut previous = 0
  for rule in rules {
    if previous == rule.priority {
      raise InvalidPriority
    }
    previous = rule.priority
    for area in rule.areas {
      let work = (area.right - area.left + 1) * (area.bottom - area.top + 1)
      if work > work_left {
        raise BudgetExceeded
      }
      work_left -= work
      for row in area.top..<=area.bottom {
        for col in area.left..<=area.right {
          let index = (row - 1) * cols + col - 1
          match cells[index] {
            None => cells[index] = Some([rule])
            Some(list) =>
              // A multi-area sqref can mention the same cell more than once.
              if list[list.length() - 1].priority != rule.priority {
                list.push(rule)
              }
          }
        }
      }
    }
  }
  cells
}
