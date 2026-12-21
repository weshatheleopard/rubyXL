# frozen_string_literal: true

require 'spec_helper'
require 'rubyXL/convenience_methods/workbook'

describe RubyXL::Workbook do
  subject do
    workbook  = RubyXL::Workbook.new
    worksheet = workbook.add_worksheet('Test Worksheet')

    11.times do |y|
      11.times do |x|
        worksheet.add_cell(y, x, "#{x}:#{y}", "F#{x}:#{y}")
      end
    end

    workbook
  end

  describe '.new' do
    it 'should automatically create a blank worksheet named "Sheet1"' do
      expect(subject[0]).not_to be_nil
      expect(subject[0].sheet_name).to eq('Sheet1')
    end
  end

  describe '[]' do
    it 'should properly locate worksheet by index' do
      expect(subject[1]).not_to be_nil
      expect(subject[1].sheet_name).to eq('Test Worksheet')
    end

    it 'should properly locate worksheet by name' do
      expect(subject['Test Worksheet']).not_to be_nil
      expect(subject['Test Worksheet'].sheet_name).to eq('Test Worksheet')
    end
  end

  describe '.add_worksheet' do
    it 'when not given a name, it should automatically pick a name "SheetX" that is not taken yet' do
      expect(subject['Sheet2']).to be_nil
      subject.add_worksheet
      expect(subject['Sheet2']).not_to be_nil
      expect(subject['Sheet2'].sheet_name).to eq('Sheet2')

      expect(subject['Sheet3']).to be_nil
      subject.add_worksheet
      expect(subject['Sheet3']).not_to be_nil
      expect(subject['Sheet3'].sheet_name).to eq('Sheet3')
    end
  end

  describe '.get_fill_color' do
    it 'should return the fill color of a particular style attribute' do
      subject[1][1][1].change_fill('000000')
      expect(subject.get_fill_color(subject.cell_xfs[subject[1][1][1].style_index])).to eq('000000')
    end

    it 'should return white (ffffff) if no fill color is specified in style' do
      expect(subject.get_fill_color(subject.cell_xfs[subject[1][1][1].style_index])).to eq('ffffff')
    end
  end

  describe '.application' do
    it 'should contain default application string' do
      expect(subject.application).to eq(RubyXL::Workbook::APPLICATION)
    end

    it 'should set application properly' do
      subject.application = 'TEST APPLICATION'
      expect(subject.application).to eq('TEST APPLICATION')
    end
  end

  describe '.company' do
    it 'should have default company empty' do
      expect(subject.company).to eq('')
    end

    it 'should set company properly' do
      subject.company = 'TEST COMPANY'
      expect(subject.company).to eq('TEST COMPANY')
    end
  end

  describe '.appversion' do
    it 'should contain default appversion' do
      expect(subject.appversion).to eq(RubyXL::Workbook::APPVERSION)
    end

    it 'should set appversion properly' do
      subject.appversion = '12.34'
      expect(subject.appversion).to eq('12.34')
    end
  end

  describe '.creator' do
    it 'should contain default creator' do
      expect(subject.creator).to be_nil
    end

    it 'should set creator properly' do
      subject.creator = 'Some Creative Guy'
      expect(subject.creator).to eq('Some Creative Guy')
    end
  end

  describe '.modifier' do
    it 'should contain no modifier by default' do
      expect(subject.modifier).to be_nil
    end

    it 'should set modifier properly' do
      subject.modifier = 'Some Editor Guy'
      expect(subject.modifier).to eq('Some Editor Guy')
    end
  end

  describe '.created_at' do
    it 'should contain current time by default' do
      expect(subject.created_at).to be_a_kind_of(Time)
    end

    it 'should set modifier properly' do
      dt = Time.at(Time.now.to_i) # Strip time of microseconds
      subject.created_at = dt
      expect(subject.created_at.to_time).to eq(dt)
    end
  end

  describe '.created_at' do
    it 'should contain current time by default' do
      expect(subject.modified_at).to be_a_kind_of(Time)
    end

    it 'should set modified time properly' do
      dt = Time.at(Time.now.to_i) # Strip time of microseconds
      subject.modified_at = dt
      expect(subject.modified_at.to_time).to eq(dt)
    end
  end

  describe '.title' do
    it 'should contain default title' do
      expect(subject.title).to be_nil
    end

    it 'should set title properly' do
      subject.title = 'TITLE'
      expect(subject.title).to eq('TITLE')
    end
  end

  describe '.stream' do
    it 'It should not be confused by missing sheet_id' do
      subject[0].sheet_id = 1
      subject.add_worksheet('Sheet2')
      subject.stream
    end

    it 'should raise error if bad characters are present in worksheet name' do
      workbook = RubyXL::Workbook.new
      workbook[0].sheet_name = 'Sheet007'
      expect{ workbook.stream }.to_not raise_error

      '\\/*[]:?'.each_char { |char|
        workbook = RubyXL::Workbook.new
        workbook[0].sheet_name = "Sheet#{char}007"
        expect{ workbook.stream }.to raise_error(RuntimeError)
      }
    end
  end

  describe '.content_type' do
    it 'should return the content type of a regular workbook' do
      expect(RubyXL::Workbook.new.content_type).to eq(RubyXL::Workbook::CONTENT_TYPE)
    end

    it 'should return the content type of a template' do
      workbook = RubyXL::Workbook.new
      workbook.is_template = true
      expect(workbook.content_type).to eq(RubyXL::Workbook::CONTENT_TYPE_TEMPLATE)
    end

    it 'should return the content type of a workbook with macros' do
      workbook = RubyXL::Workbook.new
      workbook.macros = RubyXL::MacrosFile.new(RubyXL::OOXMLTopLevelObject::ROOT.join('xl', 'vbaProject.bin'), 'macros')
      expect(workbook.content_type).to eq(RubyXL::Workbook::CONTENT_TYPE_WITH_MACROS)
    end

    it 'should return the content type of a template with macros' do
      workbook = RubyXL::Workbook.new
      workbook.is_template = true
      workbook.macros = RubyXL::MacrosFile.new(RubyXL::OOXMLTopLevelObject::ROOT.join('xl', 'vbaProject.bin'), 'macros')
      expect(workbook.content_type).to eq(RubyXL::Workbook::CONTENT_TYPE_TEMPLATE_WITH_MACROS)
    end

    it 'should write a workbook with macros' do
      workbook = RubyXL::Workbook.new
      workbook.macros = RubyXL::MacrosFile.new(RubyXL::OOXMLTopLevelObject::ROOT.join('xl', 'vbaProject.bin'), 'macros')

      Zip::File.open_buffer(workbook.stream) { |zf|
        expect(zf.read('[Content_Types].xml')).to include(RubyXL::Workbook::CONTENT_TYPE_WITH_MACROS)
        expect(zf.read('xl/vbaProject.bin')).to eq('macros')
      }
    end
  end

  describe '.collect_related_objects' do
    it 'should not save shared strings if there are none' do
      wb = RubyXL::Workbook.new
      expect(wb.root.collect_related_objects.map(&:class).include?(::RubyXL::SharedStringsTable)).to be false
      Zip::File.open_buffer(wb.stream) { |zf|
        expect(zf.entries.any? { |e| e.name =~ /sharedstrings/i }).to be false
      }

      wb.shared_strings_container.add('test')
      expect(wb.root.collect_related_objects.map(&:class).include?(::RubyXL::SharedStringsTable)).to be true
      Zip::File.open_buffer(wb.stream) { |zf|
        expect(zf.entries.any? { |e| e.name =~ /sharedstrings/i }).to be true
      }
    end
  end

  describe 'defined names' do
    it 'should add and access defined names properly' do
      wb = RubyXL::Workbook.new
      wb.define_new_name('TEST', 'Sheet1!$A$2')

      wb2 = RubyXL::Parser.parse_buffer(wb.stream)
      expect(wb2.get_defined_name('TEST')).to_not be_nil
      expect(wb2.get_defined_name('TEST').reference).to eq('Sheet1!$A$2')
      expect(wb2.get_defined_name('TEST2')).to be_nil
    end
  end

  describe '.num_to_date' do
    it 'should properly convert known corner cases' do
      expect(subject.num_to_date('44927.666666666664')).to eq(DateTime.new(2023, 1, 1, 16))
      expect(subject.num_to_date('45000.1')).to eq(DateTime.new(2023, 3, 15, 2, 24))
      expect(subject.num_to_date('25569.00001157407')).to eq(DateTime.new(1970, 1, 1, 0, 0, 1))
    end

  end
end
