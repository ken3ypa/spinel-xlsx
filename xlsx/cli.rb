# frozen_string_literal: true

require "json"
require "csv"

module Xlsx
  module CLI
    ERROR_TOKENS = {
      "#REF!" => true,
      "#DIV/0!" => true,
      "#VALUE!" => true,
      "#NAME?" => true,
      "#N/A" => true,
      "#NUM!" => true,
      "#NULL!" => true
    }

    MAX_SAFE_INT = 9_007_199_254_740_992

    module_function

    def run(argv, out: $stdout, err: $stderr)
      if argv.empty? || argv[0] == "-h" || argv[0] == "--help" || argv[0] == "help"
        out.puts usage
        return 0
      end

      if argv[0] == "-v" || argv[0] == "--version"
        out.puts "xlsx #{VERSION}"
        return 0
      end

      cmd = argv[0]
      rest = argv[1, argv.length - 1] || []

      if cmd == "inspect"
        cmd_inspect(rest, out, err)
      elsif cmd == "diff"
        cmd_diff(rest, out, err)
      elsif cmd == "textconv"
        cmd_textconv(rest, out, err)
      elsif cmd == "convert"
        cmd_convert(rest, out, err)
      elsif cmd == "audit"
        cmd_audit(rest, out, err)
      else
        err.puts "Unknown command: #{cmd}"
        err.puts usage
        2
      end
    rescue Error, SystemCallError => e
      err.puts "Error: #{e.message}"
      2
    end

    def usage
      <<~TEXT
        Usage: xlsx <command> [options]

        Commands:
          inspect <file.xlsx> [--rows N]
          diff <a.xlsx> <b.xlsx> [--sheet NAME]
          textconv <file.xlsx>
          convert <file.xlsx> [--format csv|json|jsonl|md] [--sheet NAME_OR_IDX] [--no-header]
          audit <file.xlsx> [--json]
      TEXT
    end

    def format_value(val)
      if val.nil?
        ""
      elsif val.is_a?(Date) && !val.is_a?(Time)
        val.strftime("%Y-%m-%d")
      elsif val.is_a?(Time)
        val.utc.strftime("%Y-%m-%dT%H:%M:%SZ")
      else
        val.to_s
      end
    end

    def json_value(val)
      if val.nil? || val.is_a?(Integer) || val.is_a?(Float) || val == true || val == false || val.is_a?(String)
        val
      else
        format_value(val)
      end
    end

    def resolve_sheet_arg(raw)
      return 0 if raw.nil?
      return raw.to_i if raw.bytesize > 0 && digits_only?(raw)

      raw
    end

    def digits_only?(s)
      i = 0
      while i < s.bytesize
        b = s.getbyte(i)
        return false if b < 48 || b > 57

        i += 1
      end
      true
    end

    def cmd_inspect(args, out, err)
      file = nil
      preview_rows = 5
      i = 0
      while i < args.length
        if args[i] == "--rows" && i + 1 < args.length
          preview_rows = args[i + 1].to_i
          i += 2
        elsif args[i].start_with?("-")
          err.puts "Unknown option: #{args[i]}"
          return 2
        else
          file = args[i]
          i += 1
        end
      end

      if file.nil?
        err.puts "Usage: xlsx inspect <file.xlsx> [--rows N]"
        return 2
      end

      bytes = File.binread(file)
      reader = Reader.new(bytes)
      out.puts "File: #{file} (#{bytes.bytesize} bytes)"
      out.puts "Date system: #{reader.date1904 ? '1904' : '1900'}"
      out.puts "Shared strings: #{reader.shared_strings.length}"
      out.puts "Sheets (#{reader.sheets.length}):"

      reader.sheets.each do |info|
        max_row = -1
        max_col = -1
        cell_count = 0
        formula_count = 0
        error_count = 0
        reader.each_cell(info.index) do |c|
          cell_count += 1
          max_row = c.row if c.row > max_row
          max_col = c.col if c.col > max_col
          formula_count += 1 unless c.formula.nil?
          error_count += 1 if c.type == "e"
        end
        rows = max_row + 1
        cols = max_col + 1
        out.puts "  [#{info.index}] #{info.name} (#{info.state}) #{rows}x#{cols} cells=#{cell_count} formulas=#{formula_count} errors=#{error_count}"
      end

      if preview_rows > 0 && !reader.sheets.empty?
        first = reader.sheets[0]
        out.puts ""
        out.puts "Preview (#{first.name}, first #{preview_rows} rows):"
        shown = 0
        reader.each_row(first.index) do |row|
          break if shown >= preview_rows

          out.puts "  #{shown + 1}: #{row.map { |v| format_value(v) }.join("\t")}"
          shown += 1
        end
      end
      0
    end

    def cmd_textconv(args, out, err)
      file = args[0]
      if file.nil?
        err.puts "Usage: xlsx textconv <file.xlsx>"
        return 2
      end

      reader = Xlsx.open(file)
      reader.sheets.each do |info|
        out.puts "=== Sheet: #{info.name} (#{info.state}) ==="
        reader.each_cell(info.index) do |c|
          val_s = format_value(c.value).gsub("\r", "\\r").gsub("\n", "\\n")
          if c.formula
            out.puts "#{c.ref}\t=#{c.formula}\t#{val_s}"
          else
            out.puts "#{c.ref}\t#{val_s}"
          end
        end
      end
      0
    end

    def cmd_diff(args, out, err)
      files = []
      only_sheet = nil
      i = 0
      while i < args.length
        if args[i] == "--sheet" && i + 1 < args.length
          only_sheet = args[i + 1]
          i += 2
        elsif args[i].start_with?("-")
          err.puts "Unknown option: #{args[i]}"
          return 2
        else
          files << args[i]
          i += 1
        end
      end

      if files.length != 2
        err.puts "Usage: xlsx diff <a.xlsx> <b.xlsx> [--sheet NAME]"
        return 2
      end

      ra = Xlsx.open(files[0])
      rb = Xlsx.open(files[1])
      names_a = ra.sheet_names
      names_b = rb.sheet_names
      all_names = []
      names_a.each { |n| all_names << n unless all_names.include?(n) }
      names_b.each { |n| all_names << n unless all_names.include?(n) }

      diffs = 0
      all_names.each do |name|
        next if only_sheet && name != only_sheet

        in_a = names_a.include?(name)
        in_b = names_b.include?(name)
        if !in_a
          out.puts "+ Sheet #{name}"
          diffs += 1
          next
        end
        if !in_b
          out.puts "- Sheet #{name}"
          diffs += 1
          next
        end

        cells_a = {}
        ra.each_cell(name) { |c| cells_a[c.ref] = c }
        cells_b = {}
        rb.each_cell(name) { |c| cells_b[c.ref] = c }

        refs = []
        cells_a.each_key { |k| refs << k }
        cells_b.each_key { |k| refs << k unless cells_a.key?(k) }
        refs.sort_by! { |ref| CellRef.parse(ref) }

        refs.each do |ref|
          ca = cells_a[ref]
          cb = cells_b[ref]
          if ca.nil?
            out.puts "+ [#{name}] #{ref}: #{cell_summary(cb)}"
            diffs += 1
          elsif cb.nil?
            out.puts "- [#{name}] #{ref}: #{cell_summary(ca)}"
            diffs += 1
          elsif ca.value != cb.value || ca.formula != cb.formula
            out.puts "~ [#{name}] #{ref}: #{cell_summary(ca)} -> #{cell_summary(cb)}"
            diffs += 1
          end
        end
      end

      diffs == 0 ? 0 : 1
    end

    def cell_summary(cell)
      v = cell.value
      shown =
        if v.is_a?(Integer) || v.is_a?(Float) || v == true || v == false
          v.to_s
        elsif v.nil?
          "nil"
        else
          format_value(v).inspect
        end
      if cell.formula
        "=#{cell.formula} (#{shown})"
      else
        shown
      end
    end

    def cmd_convert(args, out, err)
      file = nil
      format = "csv"
      sheet_arg = nil
      no_header = false

      i = 0
      while i < args.length
        if args[i] == "--format" && i + 1 < args.length
          format = args[i + 1].downcase
          i += 2
        elsif args[i] == "--sheet" && i + 1 < args.length
          sheet_arg = args[i + 1]
          i += 2
        elsif args[i] == "--no-header"
          no_header = true
          i += 1
        elsif args[i].start_with?("-")
          err.puts "Unknown option: #{args[i]}"
          return 2
        else
          file = args[i]
          i += 1
        end
      end

      if file.nil?
        err.puts "Usage: xlsx convert <file.xlsx> [--format csv|json|jsonl|md] [--sheet NAME_OR_IDX] [--no-header]"
        return 2
      end

      sheet = resolve_sheet_arg(sheet_arg)
      reader = Xlsx.open(file)

      if format == "csv"
        reader.each_row(sheet) do |row|
          out.puts CSV.generate_line(row.map { |v| format_value(v) }).chomp
        end
      elsif format == "json"
        if no_header
          arr = reader.read(sheet).map { |row| row.map { |v| json_value(v) } }
          out.puts JSON.generate(arr)
        else
          arr = []
          reader.each_hash(sheet) do |h|
            obj = {}
            h.each { |k, v| obj[k] = json_value(v) }
            arr << obj
          end
          out.puts JSON.generate(arr)
        end
      elsif format == "jsonl"
        if no_header
          reader.each_row(sheet) do |row|
            out.puts JSON.generate(row.map { |v| json_value(v) })
          end
        else
          reader.each_hash(sheet) do |h|
            obj = {}
            h.each { |k, v| obj[k] = json_value(v) }
            out.puts JSON.generate(obj)
          end
        end
      elsif format == "md" || format == "markdown"
        rows = reader.read(sheet)
        return 0 if rows.empty?

        max_cols = 0
        rows.each { |r| max_cols = r.length if r.length > max_cols }
        return 0 if max_cols == 0

        write_md_row(out, rows[0], max_cols)
        sep = []
        max_cols.times { sep << "---" }
        out.puts "| #{sep.join(' | ')} |"
        idx = 1
        while idx < rows.length
          write_md_row(out, rows[idx], max_cols)
          idx += 1
        end
      else
        err.puts "Unsupported format: #{format} (expected csv, json, jsonl, md)"
        return 2
      end
      0
    end

    def write_md_row(out, row, max_cols)
      cells = []
      i = 0
      while i < max_cols
        v = i < row.length ? format_value(row[i]) : ""
        v = v.gsub("|", "\\|").gsub("\r\n", " ").gsub("\n", " ").gsub("\r", " ")
        cells << v
        i += 1
      end
      out.puts "| #{cells.join(' | ')} |"
    end

    def cmd_audit(args, out, err)
      file = nil
      as_json = false
      i = 0
      while i < args.length
        if args[i] == "--json"
          as_json = true
          i += 1
        elsif args[i].start_with?("-")
          err.puts "Unknown option: #{args[i]}"
          return 2
        else
          file = args[i]
          i += 1
        end
      end

      if file.nil?
        err.puts "Usage: xlsx audit <file.xlsx> [--json]"
        return 2
      end

      reader = Xlsx.open(file)
      findings = []

      reader.sheets.each do |info|
        if info.hidden?
          findings << {
            "kind" => "hidden_sheet",
            "sheet" => info.name,
            "ref" => "",
            "detail" => "Sheet state is #{info.state}"
          }
        end

        col_types = {}
        reader.each_cell(info.index) do |c|
          if c.type == "e" || (c.value.is_a?(String) && ERROR_TOKENS[c.value])
            findings << {
              "kind" => "formula_error",
              "sheet" => info.name,
              "ref" => c.ref,
              "detail" => "Error value #{c.value}#{c.formula ? " from =#{c.formula}" : ''}"
            }
          end

          if c.type == "n" && c.raw_value && integer_string_exceeds_safe?(c.raw_value)
            findings << {
              "kind" => "precision_loss",
              "sheet" => info.name,
              "ref" => c.ref,
              "detail" => "Integer #{c.raw_value} exceeds IEEE-754 2^53 safe range"
            }
          end

          if c.row > 0 && !c.value.nil? && c.type != "e"
            t = classify_type(c.value)
            col_types[c.col] ||= {}
            col_types[c.col][t] = true
          end
        end

        col_types.keys.sort.each do |col_idx|
          types = col_types[col_idx].keys.sort
          if types.length > 1
            findings << {
              "kind" => "mixed_column_types",
              "sheet" => info.name,
              "ref" => CellRef.index_to_col(col_idx),
              "detail" => "Column #{CellRef.index_to_col(col_idx)} mixes types: #{types.join(', ')}"
            }
          end
        end
      end

      if as_json
        out.puts JSON.generate({ "file" => file, "issue_count" => findings.length, "issues" => findings })
      elsif findings.empty?
        out.puts "OK: no issues found in #{file}"
      else
        findings.each do |f|
          loc = f["ref"].empty? ? "[#{f['sheet']}]" : "[#{f['sheet']}] #{f['ref']}"
          out.puts "#{f['kind']} #{loc}: #{f['detail']}"
        end
      end

      findings.empty? ? 0 : 1
    end

    def integer_string_exceeds_safe?(raw)
      return false unless raw.bytesize >= 16

      i = 0
      first = raw.getbyte(0)
      i = 1 if first == 45 || first == 43
      while i < raw.bytesize
        b = raw.getbyte(i)
        return false if b < 48 || b > 57

        i += 1
      end
      raw.to_i.abs > MAX_SAFE_INT
    end

    def classify_type(val)
      if val.is_a?(Integer) || val.is_a?(Float)
        "number"
      elsif val.is_a?(Date) || val.is_a?(Time)
        "date"
      elsif val == true || val == false
        "boolean"
      else
        "string"
      end
    end
  end
end
