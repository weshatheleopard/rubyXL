# frozen_string_literal: true

require 'spec_helper'

describe RubyXL::ColumnRange do

  describe '.include' do
    context 'ColumnRange(1..3)' do
      subject do
        RubyXL::ColumnRange.new(:min => 1, :max => 3) # A through C
      end

      it 'should include colum A (index 0)' do
        expect(subject.include?(0)).to be true
      end

      it 'should include colum B (index 1)' do
        expect(subject.include?(1)).to be true
      end

      it 'should include colum C (index 2)' do
        expect(subject.include?(2)).to be true
      end

      it 'should include colum D (index 3)' do
        expect(subject.include?(3)).to be false
      end
    end

    context 'ColumnRange(2..3)' do
      subject do
        RubyXL::ColumnRange.new(:min => 2, :max => 3) # B through C
      end

      it 'should noy include colum A (index 0)' do
        expect(subject.include?(0)).to be false
      end
    end
  end
end
