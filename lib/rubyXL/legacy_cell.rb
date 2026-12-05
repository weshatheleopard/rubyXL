module RubyXL
  module LegacyCell
    def workbook
      @worksheet.workbook
    end

    private

    def validate_worksheet
      return if @worksheet&.[](row)&.[](column).equal?(self)
      raise RuntimeError, "Cell #{self} is not in worksheet #{worksheet}"
    end

    def validate_workbook
      unless workbook.nil? || workbook.worksheets.nil?
        workbook.worksheets.each { |sheet|
          unless sheet.nil? || sheet.sheet_data.nil? || sheet.sheet_data[row].nil?
            return if sheet.sheet_data[row][column] == self
          end
        }
      end
      raise RuntimeError, "Cell #{self} is not in workbook #{workbook}"
    end

  end
end
