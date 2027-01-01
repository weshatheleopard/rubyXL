module RubyXL
  module LegacyWorksheet
    TEXT_LENGTH_LIMIT_IN_CELL = 32767 # 2 ** 15 - 1

    include Enumerable

    def initialize(params = {})
      super
      self.workbook   = params[:workbook]
      self.sheet_name = params[:sheet_name]
      self.sheet_id   = params[:sheet_id]
      self.sheet_data = RubyXL::SheetData.new
      self.cols = RubyXL::ColumnRanges.new
      @comments = [] # Do not optimize! These are arrays, so they will share the pointer!
      @printer_settings = []
      @generic_storage = []
    end

    def add_cell(row_index = 0, column_index = 0, data = '', formula = nil, overwrite = true)
      validate_workbook
      validate_nonnegative(row_index)
      validate_nonnegative(column_index)
      row = sheet_data.rows[row_index] || add_row(row_index)

      c = row.cells[column_index]

      if overwrite || c.nil?
        c = RubyXL::Cell.new
        c.worksheet = self
        c.row = row_index
        c.column = column_index

        if formula then
          c.formula = RubyXL::Formula.new(:expression => formula)
          c.raw_value = data
        else
          case data
          when Numeric          then c.raw_value = data
          when String           then
            if data.length > TEXT_LENGTH_LIMIT_IN_CELL
              raise ArgumentError, "The maximum length of cell contents (text) is #{TEXT_LENGTH_LIMIT_IN_CELL} characters"
            end
            c.raw_value = data
            c.datatype = RubyXL::DataType::RAW_STRING
            if data.match?( URI::DEFAULT_PARSER.make_regexp ) # If content is a URL then use the HYPERLINK formula to make it clickable.
              c.formula = RubyXL::Formula.new(:expression => %(HYPERLINK("#{ data }")))
            end
          when RubyXL::RichText then
            if data.to_s.length > TEXT_LENGTH_LIMIT_IN_CELL
              raise ArgumentError, "The maximum length of cell contents (text) is #{TEXT_LENGTH_LIMIT_IN_CELL} characters"
            end
            c.is = data
            c.datatype = RubyXL::DataType::INLINE_STRING
          when Time, Date, DateTime then
            c.raw_value = workbook.date_to_num(data)
          when TrueClass, FalseClass then
            c.raw_value = data ? 1 : 0
            c.datatype = RubyXL::DataType::BOOLEAN
          when NilClass then nil
          end
        end

        range = cols&.locate_range(column_index)
        c.style_index = row.style_index || range&.style_index || 0
        row.cells[column_index] = c
      end

      c
    end

    private

    # validates Workbook, ensures that this worksheet is in @workbook
    def validate_workbook
      unless @workbook.nil? || @workbook.worksheets.nil?
        return if @workbook.worksheets.any? { |sheet| sheet.equal?(self) }
      end

      raise RuntimeError, "Worksheet #{self} is not in workbook #{@workbook}"
    end

    # Ensures that storage space for a cell with +row_index+ and +column_index+
    # exists in +sheet_data+ arrays, growing them up if necessary.
    def ensure_cell_exists(row_index, column_index = 0)
      validate_nonnegative(row_index)
      validate_nonnegative(column_index)

      sheet_data.rows[row_index] || add_row(row_index)
    end

    def validate_nonnegative(row_or_col)
      raise(ArgumentError, 'Row and Column arguments must be nonnegative') if row_or_col < 0
    end
    private :validate_nonnegative
  end
end
