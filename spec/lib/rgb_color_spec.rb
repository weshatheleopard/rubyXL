# frozen_string_literal: true

require 'spec_helper'
require 'rubyXL/convenience_methods/color'

describe RubyXL::RgbColor do
  subject do
    RubyXL::RgbColor.new
  end

  describe '.to_s' do
    it 'should properly translate RGB color to string' do
      subject.r = 1
      subject.g = 2
      subject.b = 255

      expect(subject.to_s).to eq('0102ff')
    end

    it 'should properly translate RGB color with alpha value to string' do
      subject.r = 11
      subject.g = 22
      subject.b = 33
      subject.a = 255

      expect(subject.to_s).to eq('0b1621ff')
    end
  end
end
