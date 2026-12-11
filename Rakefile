require 'rubygems'

require 'bundler'
begin
  Bundler.setup(:default, :development)
rescue Bundler::BundlerError => e
  warn e.message
  warn 'Run `bundle install` to install missing gems'
  exit e.status_code
end

require 'psych'
if defined?(Psych::ClassLoader) && defined?(Psych::ClassLoader::ALLOWED_CLASSES)
  Psych::ClassLoader::ALLOWED_CLASSES << 'Gem::Specification'
end

require 'rake/testtask'
Rake::TestTask.new(:test) do |test|
  test.libs << 'lib' << 'test'
  test.pattern = 'test/**/test_*.rb'
  test.verbose = true
  test.warning = true
end

require 'rspec/core/rake_task'
RSpec::Core::RakeTask.new(:rspec)
task :default => :rspec

require 'rdoc/task'
Rake::RDocTask.new do |rdoc|
  require_relative 'lib/rubyXL/version'
  rdoc.rdoc_dir = 'rdoc'
  rdoc.title = "rubyXL #{RubyXL::VERSION}"
  rdoc.rdoc_files.include('README*')
  rdoc.rdoc_files.include('lib/**/*.rb')
end

task :preload_library do
  $LOAD_PATH.unshift File.dirname(__FILE__) + '/lib'  # Make Ruby aware of load path
  require './lib/rubyXL'
end

desc 'Dump profiling data with stackprof'
task :stackprof => :preload_library do
  require 'benchmark'
  require 'stackprof'

  spreadsheets = Dir.glob(File.join('test', 'input', '*.xls?')).sort!

  spreadsheets.each { |input|
    puts "<<<--- Profiling parsing of #{input}..."
    doc = nil
    StackProf.run(:mode => :cpu, :interval => 100,
                  :out  => "tmp/stackprof-cpu-parse-#{File.basename(input)}.dump") {
      doc = RubyXL::Parser.parse(input)
    }

    output = File.join('test', 'output', File.basename(input))
    puts "--->>> Profiling writing of #{output}..."
    StackProf.run(:mode => :cpu, :interval => 100,
                  :out  => "tmp/stackprof-cpu-write-#{File.basename(input)}.dump") {
      doc.write(output)
    }
  }
end

desc 'Dump profiling data with ruby-prof'
task :rubyprof => :preload_library do
  require 'ruby-prof'

  spreadsheets = Dir.glob(File.join('test', 'input', '*.xls?')).sort!

  spreadsheets.each { |input|
    puts "<<<--- Profiling parsing of #{input}..."
    doc = nil
    result = RubyProf::Profile.profile {
      doc = RubyXL::Parser.parse(input)
    }
    printer = RubyProf::CallStackPrinter.new(result)
    File.open("tmp/ruby-prof-parse-#{File.basename(input)}.html", 'w') { |f| printer.print(f) }

    output = File.join('test', 'output', File.basename(input))
    puts "--->>> Profiling writing of #{output}..."
    result = RubyProf::Profile.profile {
      doc.write(output)
    }
    printer = RubyProf::CallStackPrinter.new(result)
    File.open("tmp/ruby-prof-write-#{File.basename(input)}.html", 'w') { |f| printer.print(f) }
  }
end

desc 'Start IRB with all runtime dependencies loaded'
task :console => :preload_library  do
  require 'irb'
  require 'irb/completion'
  ::ARGV.pop # Do not allow IRB to grab Rake's parameter
  IRB::StartupMessage.display rescue nil
  IRB.start
end

desc 'Build gem into pkg'
task :build do
  `gem build`
end

desc 'Displays the current version'
task :version => :preload_library  do
  puts RubyXL::VERSION
end

desc 'Releases the current version'
task :release => :preload_library  do
  `gem release`
end

namespace :version do
  namespace :bump do
    desc 'Bump the major version by 1'
    task :major do
      `gem bump major --no-commit`
    end
  end
end

namespace :version do
  namespace :bump do
    desc 'Bump the minor version by 1'
    task :minor do
      `gem bump minor --no-commit`
    end
  end
end

namespace :version do
  namespace :bump do
    desc 'Bump the patch version by 1'
    task :patch do
      `gem bump patch --no-commit`
    end
  end
end
