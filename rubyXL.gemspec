# -*- encoding: utf-8 -*-
# stub: rubyXL 3.4.43 ruby lib

Gem::Specification.new do |s|
  s.name = -'rubyXL'
  s.version = -'3.4.43'

  s.required_rubygems_version = Gem::Requirement.new(-'>= 0') if s.respond_to? :required_rubygems_version=
  s.require_paths = [-'lib']
  s.authors = [-'Vivek Bhagwat', -'Wesha']
  s.date = -'2026-11-21'
  s.description = -'rubyXL is a gem which allows the parsing, creation, and manipulation of Microsoft Excel (.xlsx/.xlsm) Documents'
  s.email = -'bhagwat.vivek@gmail.com'
  s.extra_rdoc_files = [-'LICENSE.txt', -'README.rdoc']
  s.files = [
    -'LICENSE.txt',
    -'README.rdoc',
    -'Rakefile',
    -'bin/console',
    -'bin/setup',
    -'lib/rubyXL.rb',
    -'lib/rubyXL/legacy_cell.rb',
    -'lib/rubyXL/convenience_methods.rb',
    -'lib/rubyXL/convenience_methods/cell.rb',
    -'lib/rubyXL/convenience_methods/color.rb',
    -'lib/rubyXL/convenience_methods/font.rb',
    -'lib/rubyXL/convenience_methods/workbook.rb',
    -'lib/rubyXL/convenience_methods/worksheet.rb',
    -'lib/rubyXL/objects/border.rb',
    -'lib/rubyXL/objects/calculation_chain.rb',
    -'lib/rubyXL/objects/cell_style.rb',
    -'lib/rubyXL/objects/chartsheet.rb',
    -'lib/rubyXL/objects/color.rb',
    -'lib/rubyXL/objects/column_range.rb',
    -'lib/rubyXL/objects/comments.rb',
    -'lib/rubyXL/objects/connection.rb',
    -'lib/rubyXL/objects/container_nodes.rb',
    -'lib/rubyXL/objects/content_types.rb',
    -'lib/rubyXL/objects/data_validation.rb',
    -'lib/rubyXL/objects/document_properties.rb',
    -'lib/rubyXL/objects/extensions.rb',
    -'lib/rubyXL/objects/external_links.rb',
    -'lib/rubyXL/objects/fill.rb',
    -'lib/rubyXL/objects/filters.rb',
    -'lib/rubyXL/objects/font.rb',
    -'lib/rubyXL/objects/formula.rb',
    -'lib/rubyXL/objects/ooxml_object.rb',
    -'lib/rubyXL/objects/query_table.rb',
    -'lib/rubyXL/objects/reference.rb',
    -'lib/rubyXL/objects/relationships.rb',
    -'lib/rubyXL/objects/root.rb',
    -'lib/rubyXL/objects/shared_strings.rb',
    -'lib/rubyXL/objects/sheet_common.rb',
    -'lib/rubyXL/objects/sheet_data.rb',
    -'lib/rubyXL/objects/simple_types.rb',
    -'lib/rubyXL/objects/storage.rb',
    -'lib/rubyXL/objects/stylesheet.rb',
    -'lib/rubyXL/objects/text.rb',
    -'lib/rubyXL/objects/theme.rb',
    -'lib/rubyXL/objects/workbook.rb',
    -'lib/rubyXL/objects/worksheet.rb',
    -'lib/rubyXL/parser.rb',
    -'lib/rubyXL/version.rb',
    -'lib/rubyXL/legacy_worksheet.rb',
    -'rubyXL.gemspec']
  s.homepage = -'http://github.com/weshatheleopard/rubyXL'
  s.licenses = [-'MIT']
  s.rubygems_version = -'3.6.9'
  s.required_ruby_version = -'>= 3.3.14' # Given ruby2shell vulnerability, this is a must now...
  s.summary = -'rubyXL is a gem which allows the parsing, creation, and manipulation of Microsoft Excel (.xlsx/.xlsm) Documents'

  s.specification_version = 4

  s.add_runtime_dependency(-'nokogiri', [-'>= 1.10.8'])
  s.add_runtime_dependency(-'rubyzip', [-'>= 3.2.2'])
  s.add_development_dependency(-'irb', [-'>= 0'])
  s.add_development_dependency(-'rake', [-'>= 0'])
  s.add_development_dependency(-'bundler', [-'>= 0'])
  s.add_development_dependency(-'gem-release', [-'>= 0'])
  s.add_development_dependency(-'bigdecimal', [-'>= 0'])
  s.add_development_dependency(-'rspec', [-'>= 0'])
  s.add_development_dependency(-'simplecov', [-'>= 0'])
  s.add_development_dependency(-'stackprof', [-'>= 0'])
  s.add_development_dependency(-'ruby-prof', [-'>= 0'])
  s.add_development_dependency(-'rspec_junit_formatter', [-'>= 0'])
  s.add_development_dependency(-'rubocop', [-'>= 0'])
end
