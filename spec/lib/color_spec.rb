# frozen_string_literal: true

require 'spec_helper'
require 'rubyXL/convenience_methods/color'

describe RubyXL::Color do
  describe '.validate_color' do
    it 'should return true if a valid hex color without a # is passed' do
      expect(RubyXL::Color.validate_color('0fbCAd')).to eq(true)
    end

    it 'should return true if a valid hex color with alpha is passed' do
      expect(RubyXL::Color.validate_color('01AbCdeF')).to eq(true)
    end

    it 'should cause an error if an invalid hex color code or one with a # is passed' do
      expect { RubyXL::Color.validate_color('#G') }.to raise_error(ArgumentError)
      expect { RubyXL::Color.validate_color('1234567') }.to raise_error(ArgumentError)
    end
  end

  describe '#get_rgb' do
    let(:workbook) { RubyXL::Workbook.new }

    it 'resolves an indexed color from the default palette' do
      expect(RubyXL::Color.new(:indexed => 55).get_rgb(workbook)).to eq('00969696')
    end

    it 'uses the workbook palette when present and preserves the stored ARGB value' do
      palette = RubyXL::IndexedColors.new
      palette << RubyXL::Color.new(:rgb => 'FFabcdef')
      workbook.stylesheet.colors = RubyXL::Colors.new(:indexed_colors => palette)

      expect(RubyXL::Color.new(:indexed => 0).get_rgb(workbook)).to eq('FFabcdef')
    end

    it 'leaves the system foreground and background colors unresolved' do
      expect(RubyXL::Color.new(:indexed => 64).get_rgb(workbook)).to be_nil
      expect(RubyXL::Color.new(:indexed => 65).get_rgb(workbook)).to be_nil
    end
  end
end
