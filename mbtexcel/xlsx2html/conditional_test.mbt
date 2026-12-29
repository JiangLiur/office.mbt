///|
fn cell_rule(
  criteria : String,
  value : String,
  style : Int32?,
  stop~ : Bool = false,
) -> @xlsx.ConditionalFormatOptions {
  let option = @xlsx.ConditionalFormatOptions::new("cell")
  option.set_criteria(criteria)
  option.set_value(value)
  option.set_format(style)
  option.set_stop_if_true(stop)
  option
}

///|
test "conditional preview: sheet-wide priority beats XML order, independent properties survive" {
  let book = @xlsx.Workbook::new()
  let sheet = book.add_sheet("S")
  book.set_cell_int("S", "B1", 10)
  let low = book.new_conditional_style(
    @xlsx.Style::fill(@xlsx.Fill::solid("DDEEFF")).with_font(
      @xlsx.Font::with_values(bold=true),
    ),
  )
  let high = book.new_conditional_style(
    @xlsx.Style::fill(@xlsx.Fill::solid("FFABCD")),
  )
  // Two overlapping blocks with sparse priorities, in reverse priority order.
  sheet.add_conditional_format_xml(
    "<conditionalFormatting sqref=\"A1:B1\"><cfRule type=\"cellIs\" dxfId=\"\{low}\" priority=\"20\" operator=\"greaterThan\"><formula>1</formula></cfRule></conditionalFormatting>",
  )
  sheet.add_conditional_format_xml(
    "<conditionalFormatting sqref=\"B1 B3\"><cfRule type=\"cellIs\" dxfId=\"\{high}\" priority=\"2\" operator=\"equal\"><formula>10</formula></cfRule></conditionalFormatting>",
  )
  for wb in [book, @xlsx.read(@xlsx.write(book).exact_view())] {
    let html = @xlsx2html.render_workbook(wb, title="priority")
    debug_inspect(
      (
        html.contains("background-color:#FFABCD;"),
        html.contains("background-color:#DDEEFF;"),
        html.contains("font-weight:bold;"),
        html.contains("<td class=\"cf0\">10</td>"),
      ),
      content="(true, false, true, true)",
    )
  }
}

///|
test "conditional preview: stopIfTrue only stops on a match, even without a dxf" {
  let book = @xlsx.Workbook::new()
  let sheet = book.add_sheet("S")
  book.set_cell_int("S", "A1", 10)
  book.set_cell_int("S", "A2", 9)
  let id = book.new_conditional_style(
    @xlsx.Style::font(@xlsx.Font::with_values(italic=true)),
  )
  sheet.set_conditional_format("A1:A2", [
    cell_rule(">=", "10", None, stop=true),
    cell_rule(">", "0", Some(id)),
  ])
  let wb = @xlsx.read(@xlsx.write(book).exact_view())
  let html = @xlsx2html.render_workbook(wb, title="stop")
  debug_inspect(
    (
      html.contains("<td>10</td>"),
      html.contains("<td class=\"cf0\">9</td>"),
      html.contains(".cf0{font-style:italic;}"),
    ),
    content="(true, true, true)",
  )
}

///|
test "conditional preview: compare numbers before formatting and keep the base style" {
  let book = @xlsx.Workbook::new()
  let sheet = book.add_sheet("S")
  book.set_cell_float("S", "A1", 0.125)
  book.set_cell("S", "A2", "0.125")
  let base = book.new_style(@xlsx.Style::number_format("0.0%"))
  book.set_cell_style("S", "A1", base)
  let id = book.new_conditional_style(
    @xlsx.Style::font(@xlsx.Font::with_values(color="832211")),
  )
  sheet.set_conditional_format("A:A", [cell_rule(">=", "1.25E-1", Some(id))])
  let wb = @xlsx.read(@xlsx.write(book).exact_view())
  let html = @xlsx2html.render_workbook(wb, title="percent")
  debug_inspect(
    (
      html.contains("<td class=\"s\{base} cf0\">12.5%</td>"),
      html.contains("<td>0.125</td>"),
      html.contains("color:#832211;"),
    ),
    content="(true, true, true)",
  )
}

///|
test "conditional preview: unsupported rules and missing styles are visible diagnostics" {
  let book = @xlsx.Workbook::new()
  let sheet = book.add_sheet("S")
  book.set_cell_int("S", "A1", 1)
  let expression = @xlsx.ConditionalFormatOptions::new("formula")
  expression.set_criteria("SECRET(A1)")
  sheet.set_conditional_format("A1", [expression, cell_rule("=", "1", Some(88))])
  let html = @xlsx2html.render_workbook(book, title="unsupported")
  debug_inspect(
    (
      html.contains("data-code=\"unsupported-rule\""),
      html.contains("data-code=\"invalid-dxf\""),
      html.contains("SECRET"),
      html.contains("<td>1</td>"),
    ),
    content="(true, true, false, true)",
  )
}
