# frozen_string_literal: true

require 'spec_helper'

describe RubyXL::ExternalLinksFile do
  %w[xxl21 ext].each do |prefix|
    it "preserves the alternate paths to a linked workbook using the #{prefix} prefix" do
      xml = <<~XML
        <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                      xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                      xmlns:xxl21="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021" mc:Ignorable="xxl21">
          <externalBook r:id="rId1">
            <xxl21:alternateUrls driveId="drive" itemId="item">
              <xxl21:absoluteUrl r:id="rId2"/>
              <xxl21:relativeUrl r:id="rId3"/>
            </xxl21:alternateUrls>
            <sheetNames><sheetName val="Prices"/></sheetNames>
          </externalBook>
        </externalLink>
      XML

      # A different prefix may be used in the input. The compatibility list must
      # continue to refer to a declared namespace after another save.
      link = described_class.parse(xml.gsub('xxl21', prefix))
      result = Nokogiri::XML(described_class.parse(link.write_xml).write_xml, &:strict)
      urls = result.at_xpath('//xxl21:alternateUrls')
      expect(urls.xpath('*/@r:id').map(&:value)).to eq(%w[rId2 rId3])
      expect(urls['driveId']).to eq('drive')
      expect(urls['itemId']).to eq('item')
      expect(urls.parent.element_children.first).to eq(urls)
      saved_prefix = result.root['mc:Ignorable']
      expect(result.namespaces["xmlns:#{saved_prefix}"]).to eq(urls.namespace.href)
    end
  end
end
