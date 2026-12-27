# frozen_string_literal: true

require 'spec_helper'

describe RubyXL::WorkbookRoot do
  def workbook_with_shared_drawing
    workbook = RubyXL::Workbook.new
    workbook.add_worksheet('Sheet2')

    workbook.worksheets.each { |sheet|
      image = RubyXL::BinaryImageFile.new(Pathname.new('/xl/media/image1.png'), 'PNG')
      drawing = RubyXL::DrawingFile.new(Pathname.new('/xl/drawings/drawing1.xml'), '<xdr:wsDr/>')
      drawing.generic_storage = [ image ]
      drawing.relationship_container =
        RubyXL::OOXMLRelationshipsFile.new(:relationships => [
          RubyXL::Relationship.new(:id => 'rId1', :type => image.class::REL_TYPE, :target => '../media/image1.png')
        ])
      sheet.generic_storage = [ drawing ]
      sheet.relationship_container =
        RubyXL::OOXMLRelationshipsFile.new(:relationships => [
          RubyXL::Relationship.new(:id => 'rId1', :type => drawing.class::REL_TYPE, :target => '../drawings/drawing1.xml')
        ])
    }

    workbook
  end

  describe '#stream' do
    let(:binary_data) { workbook_with_shared_drawing.stream.read }

    it 'should keep the shared parts reachable from every sheet' do
      RubyXL::Parser.parse_buffer(binary_data).worksheets.each { |sheet|
        drawing = sheet.generic_storage.first
        expect(drawing).to be_an_instance_of(RubyXL::DrawingFile)
        image = drawing.generic_storage.first
        expect(image).to be_an_instance_of(RubyXL::BinaryImageFile)

        expect(image.xlsx_path.to_s).to eq('/xl/media/image1.png')
        expect(image.data).to eq('PNG')
      }
    end

    it 'keeps external references and pivot caches connected when a sheet is added' do
      workbook = RubyXL::Workbook.new
      link = RubyXL::ExternalLinksFile.new(:external_book => RubyXL::ExternalBook.new(:r_id => 'rId1'))
      cache = RubyXL::PivotCacheDefinitionFile.new(Pathname.new('/xl/pivotCache/pivotCacheDefinition1.xml'),
                                                   '<pivotCacheDefinition/>')
      workbook.generic_storage = [ link, cache ]
      workbook.relationship_container.related_files = { 'rId1' => cache, 'rId3' => link }
      workbook.external_references = RubyXL::ExternalReferences.new
      workbook.external_references << RubyXL::ExternalReference.new(:r_id => 'rId3')
      workbook.pivot_caches = RubyXL::PivotCaches.new
      workbook.pivot_caches << RubyXL::PivotCache.new(:cache_id => 0, :r_id => 'rId1')

      2.times do |i|
        workbook.add_worksheet("Added#{i}")
        workbook = RubyXL::Parser.parse_buffer(workbook.stream.read)
        rels = workbook.relationship_container
        expect(rels.related_files[workbook.external_references.first.r_id]).to be_a(RubyXL::ExternalLinksFile)
        expect(rels.related_files[workbook.pivot_caches.first.r_id]).to be_a(RubyXL::PivotCacheDefinitionFile)
        expect(rels.relationships.map(&:id).uniq.size).to eq(rels.relationships.size)
      end
    end
  end
end
