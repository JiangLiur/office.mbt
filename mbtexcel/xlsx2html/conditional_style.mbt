///|
// Keep properties independent: an earlier fill wins over another fill, but
// must not hide a later font declaration or a base number format.
priv struct CfStyle {
  mut fill : String?
  mut color : String?
  mut bold : Bool?
  mut italic : Bool?
}

///|
fn CfStyle::empty() -> CfStyle {
  { fill: None, color: None, bold: None, italic: None, }
}

///|
fn cf_style(
  book : @xlsx.Workbook,
  id : String?,
  priority : Int32,
  issues : CfIssues,
) -> CfStyle {
  let result = CfStyle::empty()
  guard id is Some(raw) else { return result }
  let style = book.get_conditional_style(@string.parse_int(raw, radix=10)) catch {
    _ => {
      issues.add("invalid-dxf", priority)
      return result
    }
  }
  let mut partial = style.border is Some(_) ||
    style.number_format is Some(_) ||
    style.alignment is Some(_) ||
    style.protection is Some(_)
  if style.font is Some(font) {
    result.bold = font.bold
    result.italic = font.italic
    if font.color is Some(_) ||
      font.color_theme is Some(_) ||
      font.color_indexed is Some(_) {
      result.color = resolved_css_color(
        font.color,
        font.color_theme,
        font.color_indexed,
        font.color_tint,
        Some(book),
      )
      if result.color is None {
        partial = true
      }
    }
    if font.strike is Some(_) ||
      font.underline is Some(_) ||
      font.size is Some(_) ||
      font.family is Some(_) ||
      font.outline is Some(_) ||
      font.shadow is Some(_) ||
      font.condense is Some(_) ||
      font.extended is Some(_) ||
      font.vert_align is Some(_) ||
      font.charset is Some(_) ||
      font.family_number is Some(_) ||
      font.scheme is Some(_) {
      partial = true
    }
  }
  if style.fill is Some(fill) {
    // A dxf usually stores solid colors in bgColor. Both foreground-only
    // programmatic styles and background-only imported styles are common.
    if fill.typ == Some("pattern") && fill.pattern == Some(1) {
      let rgb = fill.colors.bind(colors => {
        match colors.get(1) {
          Some(value) => Some(value)
          None => colors.get(0)
        }
      })
      let bg = fill.bg_theme is Some(_) ||
        fill.bg_indexed is Some(_) ||
        fill.bg_tint is Some(_)
      result.fill = resolved_css_color(
        rgb,
        if bg {
          fill.bg_theme
        } else {
          fill.fg_theme
        },
        if bg {
          fill.bg_indexed
        } else {
          fill.fg_indexed
        },
        if bg {
          fill.bg_tint
        } else {
          fill.fg_tint
        },
        Some(book),
      )
    }
    if result.fill is None {
      partial = true
    }
  }
  if partial {
    issues.add("unsupported-dxf", priority)
  }
  result
}

///|
fn cf_class(
  rules : ArrayView[CfRule],
  number : Double?,
  styles : Map[String, Int32],
  issues : CfIssues,
) -> String? {
  guard number is Some(value) && !value.is_nan() && !value.is_inf() else {
    issues.add("no-numeric-value", 0)
    return None
  }
  let selected = CfStyle::empty()
  for rule in rules {
    if !rule.condition.matches(value) {
      continue
    }
    if selected.fill is None {
      selected.fill = rule.style.fill
    }
    if selected.color is None {
      selected.color = rule.style.color
    }
    if selected.bold is None {
      selected.bold = rule.style.bold
    }
    if selected.italic is None {
      selected.italic = rule.style.italic
    }
    if rule.stop {
      break
    }
  }
  let css = StringBuilder()
  if selected.bold is Some(bold) {
    css.write_string(
      if bold {
        "font-weight:bold;"
      } else {
        "font-weight:normal;"
      },
    )
  }
  if selected.italic is Some(italic) {
    css.write_string(
      if italic {
        "font-style:italic;"
      } else {
        "font-style:normal;"
      },
    )
  }
  if selected.color is Some(color) {
    css.write_string("color:\{color};")
  }
  if selected.fill is Some(fill) {
    // A base gradient would otherwise obscure a solid conditional fill.
    css.write_string("background-image:none;background-color:\{fill};")
  }
  if css.is_empty() {
    return None
  }
  let declarations = css.to_string()
  let id = match styles.get(declarations) {
    Some(id) => id
    None => {
      let id = styles.length()
      styles[declarations] = id
      id
    }
  }
  Some("cf\{id}")
}

///|
// Aggregate by reason within each sheet. Keys are constants and metadata is
// numeric. No workbook-supplied formulas or style strings reach this markup.
priv struct CfIssues {
  reasons : Map[String, (Int32, Int32)]
}

///|
fn CfIssues::add(self : CfIssues, code : String, priority : Int32) -> Unit {
  let (count, first) = self.reasons.get(code).unwrap_or((0, priority))
  self.reasons[code] = (count + 1, first)
}

///|
fn CfIssues::write_to(self : CfIssues, body : StringBuilder) -> Unit {
  if self.reasons.is_empty() {
    return
  }
  body.write_string(
    "<details class=\"cf-diagnostics\"><summary>Conditional formatting preview is incomplete</summary><ul>\n",
  )
  for code, pair in self.reasons {
    let (count, first) = pair
    let message = match code {
      "unsupported-rule" => "Unsupported conditional rule type"
      "unsupported-condition" =>
        "Only numeric cell comparisons with literal thresholds are supported"
      "uncertain-stop" =>
        "An unknown stop condition blocks lower-priority rules in its range"
      "invalid-dxf" => "Missing or invalid differential style"
      "unsupported-dxf" =>
        "Some differential style properties could not be rendered"
      "no-numeric-value" => "Cells without stored numeric values were skipped"
      "invalid-priority" =>
        "Invalid or duplicate priority. Conditional styles omitted"
      "invalid-range" => "Invalid conditional range. Conditional styles omitted"
      "budget-exceeded" =>
        "Preview work limit exceeded. Conditional styles omitted"
      _ => "Invalid conditional formatting. Conditional styles omitted"
    }
    let priority = if first > 0 {
      " data-first-priority=\"\{first}\""
    } else {
      ""
    }
    body.write_string(
      "<li data-code=\"\{code}\" data-count=\"\{count}\"\{priority}>\{message} (\{count})</li>\n",
    )
  }
  body.write_string("</ul></details>\n")
}
