///|
test "style-only cells stay valueless in XML, typed reads and formulas" {
  let book = @xlsx.Workbook::new()
  ignore(book.add_sheet("S"))
  let id = book.new_style(@xlsx.Style::fill(@xlsx.Fill::solid("DDEBF7")))
  book.set_cell_style("S", "A1", id)
  book.set_cell_style_rc("S", 2, 1, id)
  book.set_cell_formula("S", "B1", "ISBLANK(A1)")
  book.set_cell_formula("S", "B2", "COUNTA(A1:A2)")
  for wb in [book, @xlsx.read(book.write_to_buffer())] {
    let zip = @zip.read_all(wb.write_to_buffer())
    let xml = @encoding/utf8.decode(
      zip.get("xl/worksheets/sheet1.xml").unwrap(),
    )
    debug_inspect(
      (
        xml.contains("<c r=\"A1\" s=\"\{id}\"/>"),
        xml.contains("<c r=\"A2\" s=\"\{id}\"/>"),
        zip.get("xl/sharedStrings.xml") is None,
        wb.get_cell_value_raw("S", "A1") is None,
        wb.get_cell_value_raw_rc("S", 2, 1) is None,
        wb.get_cell_style("S", "A1") == Some(id),
        wb.calc_cell_value("S", "B1"),
        wb.calc_cell_value("S", "B2"),
      ),
      content="(true, true, true, true, true, true, \"TRUE\", \"0\")",
    )
  }
}

///|
test "explicit empty strings survive styling and overwriting a styled blank" {
  let book = @xlsx.Workbook::new()
  let sheet = book.add_sheet("S")
  let id = book.new_style(@xlsx.Style::fill(@xlsx.Fill::solid("DDEBF7")))
  sheet.set_cell("A1", "")
  sheet.set_cell_style("A1", id)
  sheet.set_cell_style_rc(2, 1, id)
  sheet.set_cell_value("A2", String(""))
  sheet.set_cell_formula("B1", "ISBLANK(A1)")
  sheet.set_cell_style("B1", id)
  let restored = @xlsx.read(book.write_to_buffer())
  let zip = @zip.read_all(restored.write_to_buffer())
  let xml = @encoding/utf8.decode(zip.get("xl/worksheets/sheet1.xml").unwrap())
  debug_inspect(
    (
      xml.contains("<c r=\"A1\" s=\"\{id}\" t=\"s\"><v>0</v></c>"),
      xml.contains("<c r=\"A2\" s=\"\{id}\" t=\"s\"><v>0</v></c>"),
      restored.get_cell_value_raw("S", "A1"),
      restored.get_cell_value_raw("S", "A2"),
      restored.calc_cell_value("S", "B1"),
    ),
    content="(true, true, Some(String(\"\")), Some(String(\"\")), \"FALSE\")",
  )
}

///|
test "style-only cells keep explicit style zero and do not shadow array spills" {
  let book = @xlsx.Workbook::new()
  let sheet = book.add_sheet("S")
  sheet.set_cell_formula("A1", "SEQUENCE(2,2,10,1)")
  sheet.set_cell_style("B2", 0)
  sheet.set_cell_style_rc(2, 2, 0)
  let zip = @zip.read_all(book.write_to_buffer())
  let xml = @encoding/utf8.decode(zip.get("xl/worksheets/sheet1.xml").unwrap())
  let restored = @xlsx.read(book.write_to_buffer())
  debug_inspect(
    (
      xml.contains("<c r=\"B2\" s=\"0\"/>"),
      restored.get_cell_type("S", "B2") is None,
      restored.get_cell_value("S", "B2"),
      restored.calc_cell_value("S", "B2"),
    ),
    content="(true, true, Some(\"\"), \"13\")",
  )
}
