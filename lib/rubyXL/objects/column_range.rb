# frozen_string_literal: true

require_relative 'ooxml_object'

module RubyXL
  # http://www.datypic.com/sc/ooxml/e-ssml_col-1.html
  class ColumnRange < OOXMLObject
    define_attribute(:min,          :uint, :required => true) # First column no. (1-based)
    define_attribute(:max,          :uint, :required => true) # Last column no. (1-based)
    define_attribute(:width,        :double)
    define_attribute(:style,        :uint, :default => 0, :accessor => :style_index)
    define_attribute(:hidden,       :bool, :default => false)
    define_attribute(:bestFit,      :bool, :default => false)
    define_attribute(:customWidth,  :bool, :default => false)
    define_attribute(:phonetic,     :bool, :default => false)
    define_attribute(:outlineLevel, :int,  :default => 0)
    define_attribute(:collapsed,    :bool, :default => false)
    define_element_name 'col'

    def inspect
      "#<#{self.class} (#{(col = single_column?) ? col : "#{min}...#{max}"})>"
    end

    def delete_column(col_idx)
      col_num = col_idx + 1
      return true if single_column?&.==(col_num)
      self.min -= 1 if min > col_num
      self.max -= 1 if max >= col_num
      false
    end

    def insert_column(col_idx)
      col_num = col_idx + 1
      self.min += 1 if min >= col_num
      self.max += 1 if max >= col_idx
    end

    def include?(col_idx)
      ((min - 1) <= col_idx) && ((max - 1) >= col_idx)
    end

    def self.chars2raw(width_in_chars)
      ((width_in_chars + (5.0 / RubyXL::Font::MAX_DIGIT_WIDTH)) * 256).to_i / 256.0
    end

    def single_column?
      (min == max) ? min : nil
    end

    DEFAULT_WIDTH = 8
  end

  class ColumnRanges < OOXMLContainerObject
    define_child_node(RubyXL::ColumnRange, :collection => true)

    define_element_name 'cols'

    # Locate an existing column range by index (zero-based). Make a new column if not found,
    # or split existing column range into multiples.
    def get_range(col_idx)
      original_range = self.locate_range(col_idx)

      col_num = col_idx + 1

      if original_range.nil? then
        new_range = RubyXL::ColumnRange.new(width: RubyXL::ColumnRange.chars2raw(RubyXL::ColumnRange::DEFAULT_WIDTH))
      else
        if original_range.single_column?&.==(col_num) then
          return original_range # Single column range, OK to change in place
        elsif original_range.min == col_num then
          new_range = original_range.dup
          original_range.min += 1
        elsif original_range.max == col_num then
          new_range = original_range.dup
          original_range.max -= 1
        else
          range_to_the_right = original_range
          range_to_the_left = original_range.dup
          range_to_the_left.max = col_idx # col_num - 1
          self << range_to_the_left

          range_to_the_right.min = col_num + 1

          new_range = original_range.dup
        end
      end

      new_range.min = new_range.max = col_num
      self << new_range
      return new_range
    end

    def locate_range(col_idx)
      self.find { |range| range.include?(col_idx) }
    end

    def insert_column(col_idx)
      self.each { |range| range.insert_column(col_idx) }
    end

    def delete_column(col_idx)
      self.reject! { |range| range.delete_column(col_idx) }
    end

    def before_write_xml
      self.sort_by!(&:min)
      !self.empty?
    end
  end
end
