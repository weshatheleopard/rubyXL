# frozen_string_literal: true

require 'spec_helper'

describe RubyXL::Reference do
  describe '.ind2ref' do
    it "should correctly return the 'Excel Style' description of cells when given a row/column number" do
      expect(RubyXL::Reference.ind2ref(0, 26)).to eq('AA1')
      expect(RubyXL::Reference.ind2ref(99, 0)).to eq('A100')
      expect(RubyXL::Reference.ind2ref(0, 26)).to eq('AA1')
      expect(RubyXL::Reference.ind2ref(0, 51)).to eq('AZ1')
      expect(RubyXL::Reference.ind2ref(0, 52)).to eq('BA1')
      expect(RubyXL::Reference.ind2ref(0, 77)).to eq('BZ1')
      expect(RubyXL::Reference.ind2ref(0, 78)).to eq('CA1')
      expect(RubyXL::Reference.ind2ref(0, 16383)).to eq('XFD1')

      expect(RubyXL::Reference.ind2ref(0, 26, true, false)).to eq('AA$1')
      expect(RubyXL::Reference.ind2ref(99, 0, true, false)).to eq('A$100')
      expect(RubyXL::Reference.ind2ref(0, 26, true, false)).to eq('AA$1')
      expect(RubyXL::Reference.ind2ref(0, 51, true, false)).to eq('AZ$1')
      expect(RubyXL::Reference.ind2ref(0, 52, true, false)).to eq('BA$1')
      expect(RubyXL::Reference.ind2ref(0, 77, true, false)).to eq('BZ$1')
      expect(RubyXL::Reference.ind2ref(0, 78, true, false)).to eq('CA$1')
      expect(RubyXL::Reference.ind2ref(0, 16383, true, false)).to eq('XFD$1')

      expect(RubyXL::Reference.ind2ref(0, 26, false, true)).to eq('$AA1')
      expect(RubyXL::Reference.ind2ref(99, 0, false, true)).to eq('$A100')
      expect(RubyXL::Reference.ind2ref(0, 26, false, true)).to eq('$AA1')
      expect(RubyXL::Reference.ind2ref(0, 51, false, true)).to eq('$AZ1')
      expect(RubyXL::Reference.ind2ref(0, 52, false, true)).to eq('$BA1')
      expect(RubyXL::Reference.ind2ref(0, 77, false, true)).to eq('$BZ1')
      expect(RubyXL::Reference.ind2ref(0, 78, false, true)).to eq('$CA1')
      expect(RubyXL::Reference.ind2ref(0, 16383, false, true)).to eq('$XFD1')

      expect(RubyXL::Reference.ind2ref(0, 26, true, true)).to eq('$AA$1')
      expect(RubyXL::Reference.ind2ref(99, 0, true, true)).to eq('$A$100')
      expect(RubyXL::Reference.ind2ref(0, 26, true, true)).to eq('$AA$1')
      expect(RubyXL::Reference.ind2ref(0, 51, true, true)).to eq('$AZ$1')
      expect(RubyXL::Reference.ind2ref(0, 52, true, true)).to eq('$BA$1')
      expect(RubyXL::Reference.ind2ref(0, 77, true, true)).to eq('$BZ$1')
      expect(RubyXL::Reference.ind2ref(0, 78, true, true)).to eq('$CA$1')
      expect(RubyXL::Reference.ind2ref(0, 16383, true, true)).to eq('$XFD$1')
    end

    it "should correctly convert back and forth between 'Excel Style' and index style cell references" do
      0.upto(16383) do |n|
        expect(RubyXL::Reference.ref2ind(RubyXL::Reference.ind2ref(n, 16383 - n))).to eq([ n, 16383 - n, false, false ])
      end
    end
  end

  describe '.valid?' do
    it 'should return true for valid references' do
      expect(RubyXL::Reference.new('C23').valid?).to be true
    end

    it 'should return false for invalid references' do
      expect(RubyXL::Reference.new('C2A').valid?).to be false
    end
  end

  describe '.ref2ind' do
    it 'should return [-1, -1] if the Excel index is not well-formed' do
      expect(RubyXL::Reference.ref2ind('A1B')).to eq([-1, -1])
    end
  end

  describe '.new' do
    it 'should take a string parameter' do
      new_ref = RubyXL::Reference.new('TestSheet!C23')
      expect(new_ref.single_cell?).to be true
      expect(new_ref.to_s).to eq 'TestSheet!C23'
    end

    it 'should take a string parameter with space in sheet name' do
      new_ref = RubyXL::Reference.new("'Test Sheet'!C23")
      expect(new_ref.single_cell?).to be true
      expect(new_ref.to_s).to eq "'Test Sheet'!C23"
    end

    it 'should take 2 coordinate parameters' do
      new_ref = RubyXL::Reference.new(11, 22)
      expect(new_ref.single_cell?).to be true
      expect(new_ref.to_s).to eq 'W12'
    end

    it 'should take 4 coordinate parameters' do
      new_ref = RubyXL::Reference.new(11, 22, 33, 44)
      expect(new_ref.single_cell?).to be false
      expect(new_ref.to_s).to eq 'AH12:AS23'
    end

    it 'should take named parameters' do
      expect(RubyXL::Reference.new(row_from: 44, row_to: 33, col_from: 22, col_to: 11).to_s).to eq('W45:L34')
    end

    it 'should default an unbounded column range to the last valid Excel column (XFD)' do
      # When the columns are left unspecified, Reference falls back to COL_MAX.
      # Excel's last column is XFD (zero-based index 16383); anything past it
      # (e.g. "XFN") is not a valid Excel reference.
      ref = RubyXL::Reference.new(5, 5, nil, nil)
      expect(RubyXL::Reference.ind2ref(0, RubyXL::Reference::COL_MAX)).to eq('XFD1')
      expect(ref.to_s).to eq('A6:XFD6')
    end
  end

  describe '.parse' do
    it 'parses variety of reference strings correctly' do
      { 'A1' => { 
          col1: 'A',
          row1: '1',
        },
        '$A$1' => {
          col1: 'A',
          row1: '1',
          col1_abs: "$",
          row1_abs: "$"
        },
        'A:XFD' => {
          col1: 'A',
          col2: 'XFD',
        },
        '$A:$XFD' => {
          col1: 'A',
          col1_abs: '$',
          col2: 'XFD',
          col2_abs: '$'
        },
        '1:1048576' => {
          row1: '1',
          row2: '1048576',
        },
        '$1:$1048576' => {
          row1: '1',
          row1_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        'A1:XFD1048576' => {
          col1: 'A',
          row1: '1',
          col2: 'XFD',
          row2: '1048576',
        },
        '$A$1:$XFD$1048576' => {
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        'TestSheet!$A$1:$XFD$1048576' => {
          sheet: "TestSheet",
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        "'Test Sheet'!$A$1:$XFD$1048576" => {
          sheet: "Test Sheet",
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        "FirstSheet:LastSheet!$A$1:$XFD$1048576" => {
          sheet: "FirstSheet",
          sheet_end: "LastSheet",
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        "'John''s Sheet:Last Sheet'!$A$1:$XFD$1048576" => {
          sheet: "John''s Sheet", # FIXME
          sheet_end: "Last Sheet",
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        "'[Some File.xlsx]First Sheet:Last Sheet'!$A$1:$XFD$1048576" => {
          filename: "Some File.xlsx",
          sheet: "First Sheet",
          sheet_end: "Last Sheet",
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        },
        "'C:\\Test Sheets\\[Some File.xlsx]First Sheet:Last Sheet'!$A$1:$XFD$1048576" => {
          filepath: "C:\\Test Sheets\\",
          filename: "Some File.xlsx",
          sheet: "First Sheet",
          sheet_end: "Last Sheet",
          col1: 'A',
          col1_abs: '$',
          row1: '1',
          row1_abs: '$',
          col2: 'XFD',
          col2_abs: '$',
          row2: '1048576',
          row2_abs: '$',
        }
      }.each_pair { |test_str, result|
        expect(RubyXL::Reference.str2parts(test_str).reject { |_, v| v.nil? || v == '' }).to eq(result)
      }
    end
  end

  describe '#==' do
    it 'compares references correctly' do
      ref1_2__1 = RubyXL::Reference.new(1, 2)
      ref1_2__2 = RubyXL::Reference.new(1, 2)
      ref1_3 = RubyXL::Reference.new(1, 3)

      expect(ref1_2__1).to eq(ref1_2__2)
      expect(ref1_2__1).not_to eq(ref1_3)
      expect(ref1_3).not_to eq(nil)
    end
  end

  describe '#cover?' do
    it 'checks if other reference is covered' do
      big_area = RubyXL::Reference.new('A1:M10')
      smailler_area = RubyXL::Reference.new('E4:G6')
      offset_area = RubyXL::Reference.new('C3:P12')

      expect(big_area.cover?(big_area)).to be true
      expect(big_area.cover?(smailler_area)).to be true
      expect(big_area.cover?(offset_area)).to be false
      expect(big_area.cover?(nil)).to be false
      expect(offset_area.cover?(smailler_area)).to be true
      expect(smailler_area.cover?(smailler_area)).to be true
    end
  end

  describe 'intersect?' do
    it 'checks if two references describe intersecting areas' do
      main_area = RubyXL::Reference.new('E5:K10')

      top_left_corner = RubyXL::Reference.new('C3:F6')
      bottom_left_corner = RubyXL::Reference.new('C9:F11')
      top_right_corner = RubyXL::Reference.new('I3:L6')
      bottom_right_corner = RubyXL::Reference.new('I9:L11')
      offset_area = RubyXL::Reference.new('G7:P15')

      expect(top_left_corner.intersect?(main_area)).to be true
      expect(bottom_left_corner.intersect?(main_area)).to be true
      expect(top_right_corner.intersect?(main_area)).to be true
      expect(bottom_right_corner.intersect?(main_area)).to be true
      expect(offset_area.intersect?(main_area)).to be true
    end

    it 'checks if two references describe non-intersecting areas' do
      main_area = RubyXL::Reference.new('E5:K10')

      left_neighbor = RubyXL::Reference.new('A6:D9')
      right_neighbor = RubyXL::Reference.new('L1:L40')
      top_neighbor = RubyXL::Reference.new('A1:C10')
      bottom_neighbor = RubyXL::Reference.new('C11:F20')

      expect(left_neighbor.intersect?(main_area)).to be false
      expect(right_neighbor.intersect?(main_area)).to be false
      expect(top_neighbor.intersect?(main_area)).to be false
      expect(bottom_neighbor.intersect?(main_area)).to be false
    end
  end
end
