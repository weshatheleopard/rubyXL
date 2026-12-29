require_relative 'ooxml_object'

module RubyXL
  class Reference # https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/044c2ba4-098b-4b15-b960-3f7f972665df

    ROW_MAX = 1024 * 1024
    COL_MAX = 16383

    attr_reader :first_row, :last_row, :first_col, :last_col
    attr_reader :row_from_absolute, :row_to_absolute, :col_from_absolute, :col_to_absolute
    attr_reader :sheet_name

    # RubyXL::Reference.new(row, col)
    # RubyXL::Reference.new(row_from, row_to, col_from, col_to)
    # RubyXL::Reference.new(reference_string)
    # RubyXL::Reference.new(row_from:, row_to:, col_from:, col_to:)
    def initialize(*params)
      row_from = row_to = col_from = col_to = nil
      @row_from_absolute = @row_to_absolute = @col_from_absolute = @col_to_absolute = false

      case params.size
      when 4 then row_from, row_to, col_from, col_to = params
      when 2 then row_from, col_from = params
      when 1 then
        case params.first
        when Hash then
          row_from, row_to, col_from, col_to = params.first.fetch_values(:row_from, :row_to, :col_from, :col_to)
        when String then
          params = RubyXL::Reference.str2parts(params.first)

          @sheet_name, @row_from_absolute, @row_to_absolute, @col_from_absolute, @col_to_absolute =
            params.fetch_values(:sheet, :row1_abs, :row2_abs, :col1_abs, :col2_abs){nil}

          row_from = params[:row1]&.to_i&.- 1
          row_to = params[:row2]&.to_i&.- 1
          col_from = RubyXL::Reference.colref2ind(params[:col1]) || -1
          col_to = RubyXL::Reference.colref2ind(params[:col2])
        else
          raise(ArgumentError, "Invalid value for #{self.class}: #{params[0].inspect}") unless params[0].is_a?(String)
        end
      end

      @first_row = row_from || 0
      @last_row = row_to || row_from || ROW_MAX
      @first_col = col_from || 0
      @last_col = col_to || col_from || COL_MAX
    end

    COL_REGEXP = /[A-W][A-Z][A-Z]|X[A-E][A-Z]|XF[A-D]|[A-Z][A-Z]|[A-Z]/i
    ROW_REGEXP = /1?\d?\d?\d?\d?\d?\d?/
    # https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0 :
    # sheet-name-base-character = character ; MUST NOT be ', *, [, ], \, :, /, ?, or Unicode character 'END OF TEXT'
    QUOTED_SHEET_NAME_REGEXP = /(?!')(?:''|[^'*\[\]\\:\/?\x03])+(?<!')/
    # sheet-name-character = character ; MUST NOT be an operator, ', [, ], \, or ?
    # operator = ":" / comma / space / "^" / "*" / "/" / "+" / "-" / "&" / "=" / "<>" / "<" / "<=" / ">" / ">=" / "%"
    UNQUOTED_SHEET_NAME_REGEXP = /[^:, ^*\/&=<>%\[\]\\?+-]+/
    WORKBOOK_NAME_REGEXP = /\[(?<filename>(?:''|[^\[\]'\\\/\r\n]+))\]/
    FILEPATH_REGEXP = /(?<filepath>(?:''|[^\[\]'\r\n])*[\\\/])?/

    def self.str2parts(str)
      full_regexp = %r{
        \A
        (?:
          (?:
            '
            (?:(?:#{FILEPATH_REGEXP})?#{WORKBOOK_NAME_REGEXP})?
            (?<sheet>#{QUOTED_SHEET_NAME_REGEXP})(?: : (?<sheet_end>#{QUOTED_SHEET_NAME_REGEXP}) )?
            '
          |
            (?:(?:#{FILEPATH_REGEXP})?#{WORKBOOK_NAME_REGEXP})?
            (?<sheet>#{UNQUOTED_SHEET_NAME_REGEXP})(?: : (?<sheet_end>#{UNQUOTED_SHEET_NAME_REGEXP}) )?
          )
          !
        )?
        (?:
           (?<col1_abs>\$)?(?<col1>#{COL_REGEXP}) (?<row1_abs>\$)?(?<row1>#{ROW_REGEXP})
           (?: : (?<col2_abs>\$)?(?<col2>#{COL_REGEXP}) (?<row2_abs>\$)?(?<row2>#{ROW_REGEXP}) )?
        | # Entire columns
           (?<col1_abs>\$)?(?<col1>#{COL_REGEXP}) : (?<col2_abs>\$)?(?<col2>#{COL_REGEXP})
        | # Entire rows
           (?<row1_abs>\$)?(?<row1>#{ROW_REGEXP}) : (?<row2_abs>\$)?(?<row2>#{ROW_REGEXP})
        )
      \Z
      }x
      m = str.match(full_regexp)
      return {} if m.nil?
      m.named_captures.transform_keys(&:to_sym)
    end

    def row_range
      warn '[DEPRECATION] `row_range` is deprecated. Please use `first_row` and `last_row` instead.'
      @row_range ||= Range.new(@first_row, @last_row)
    end

    def col_range
      warn '[DEPRECATION] `col_range` is deprecated. Please use `first_col` and `last_col` instead.'
      @col_range ||= Range.new(@first_col, @last_col)
    end

    def single_cell?
      (@first_row == @last_row) && (@first_col == @last_col)
    end

    def valid?
      !(@first_row.negative? || @first_col.negative?)
    end

    def ==(other)
      return false unless other.is_a?(RubyXL::Reference)
      return false unless @sheet_name == other.sheet_name

      (@first_row == other.first_row) &&
        (@last_row == other.last_row) &&
        (@first_col == other.first_col) &&
        (@last_col == other.last_col)
    end

    def cover?(other)
      return false unless other.is_a?(RubyXL::Reference)
      return false if @sheet_name != other.sheet_name

      (@first_row <= other.first_row) &&
        (@last_row >= other.last_row) &&
        (@first_col <= other.first_col) &&
        (@last_col >= other.last_col)
    end

    def intersect?(other)
      return false unless other.is_a?(RubyXL::Reference)
      return false if @sheet_name != other.sheet_name

      (((@first_row <= other.first_row) && (@last_row >= other.first_row)) ||
        ((@first_row <= other.last_row) && (@last_row >= other.last_row))) &&
      (((@first_col <= other.first_col) && (@last_col >= other.first_col)) ||
          ((@first_col <= other.last_col) && (@last_col >= other.last_col)))
    end

    def to_s
      result = +''

      if @sheet_name then
        if @sheet_name.include?(' ') then
          result << "'" << @sheet_name << "'"
        else
          result << @sheet_name
        end
        result << '!'
      end

      if single_cell? then
        result << self.class.ind2ref(@first_row, @first_col, @row_from_absolute, @col_from_absolute)
      else
        result << self.class.ind2ref(@first_row, @first_col, @row_from_absolute, @col_from_absolute)
        result << ':'
        result << self.class.ind2ref(@last_row, @last_col, @row_to_absolute, @col_to_absolute)
      end
    end

    def inspect
      if single_cell? then
        "#<#{self.class} @sheet_name=#{@sheet_name} @row=#{@first_row} @col=#{@first_col}>"
      else
        "#<#{self.class} @sheet_name=#{@sheet_name} rows=#{@first_row}..#{@last_row} cols=#{@first_col}..#{@last_col}>"
      end
    end

    # Converts +row+ and +col+ zero-based indices to Excel-style cell reference
    # <0> A...Z, AA...AZ, BA... ...ZZ, AAA... ...AZZ, BAA... ...XFD <16383>
    def self.ind2ref(row = 0, col = 0, row_abs = false, col_abs = false)
      col_ref = ''

      loop do
        x = col % 26
        col_ref = ('A'.ord + x).chr + col_ref
        col = (col / 26).floor - 1
        break if col < 0
      end

      "#{'$' if col_abs}#{col_ref}#{'$' if row_abs}#{row + 1}"
    end

    # Converts Excel-style cell reference to +row+ and +col+ zero-based indices.
    def self.ref2ind(str)
      matchdata = str.match(/\A(?<cabs>\$?)(?<col>[A-Z]+)(?<rabs>\$?)(?<row>\d+)\Z/)
      return [ -1, -1 ] unless matchdata
      [  matchdata['row'].to_i - 1,
         self.colref2ind(matchdata['col']) || - 1,
         !matchdata['rabs'].empty?,
         !matchdata['cabs'].empty? ]
    end

    def self.colref2ind(colref)
      return nil if colref.nil?
      colref.each_byte.inject(0) { |col, chr| (col * 26) + (chr - 64) } - 1
    end
  end

  class Sqref < Array
    def initialize(str)
      str.split.each { |ref_str| self << RubyXL::Reference.new(ref_str) }
    end

    def to_s
      self.collect(&:to_s).join(' ')
    end
  end
end
