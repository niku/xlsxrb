# frozen_string_literal: true

require "bundler/gem_tasks"
require "rake/testtask"
require "etc"
require "fileutils"
require "open3"
require "tmpdir"

def dotnet_available?
  system("which dotnet > /dev/null 2>&1")
end

desc "Build the Open XML SDK runner"
task :build_sdk_runner do
  if dotnet_available?
    sh "dotnet build vendor/sdk_runner/sdk_runner.csproj -c Release"
  elsif File.exist?(sdk_runner_dll)
    puts "dotnet not found in PATH, but pre-built sdk_runner.dll exists. Skipping build."
  else
    warn "dotnet command not found and sdk_runner.dll is missing. Cannot build SDK runner."
  end
end

def reader_fixture_dir
  File.expand_path("test/fixtures/reader_generated", __dir__)
end

def sdk_scenario_dir
  File.expand_path("test/fixtures/sdk_scenarios", __dir__)
end

def sdk_runner_dll
  File.expand_path("vendor/sdk_runner/bin/Release/net10.0/sdk_runner.dll", __dir__)
end

def reader_fixture_specs
  Dir.glob(File.join(sdk_scenario_dir, "reader_*_generated_by_sdk.cs")).map do |scenario_path|
    scenario_name = File.basename(scenario_path, ".cs")
    [scenario_name, File.join(reader_fixture_dir, "#{scenario_name}.xlsx")]
  end
end

def reader_fixture_workers
  Integer(ENV.fetch("READER_FIXTURE_WORKERS", Etc.nprocessors))
rescue ArgumentError
  Etc.nprocessors
end

desc "Ensure SDK-generated reader fixtures exist"
task :ensure_reader_fixtures do
  missing_specs = reader_fixture_specs.reject { |_scenario_name, fixture_path| File.exist?(fixture_path) }
  next if missing_specs.empty?

  Rake::Task[:build_sdk_runner].invoke
  raise "Cannot generate #{missing_specs.size} missing reader fixture(s) because dotnet is not installed." unless dotnet_available?

  FileUtils.mkdir_p(reader_fixture_dir)

  queue = Queue.new
  missing_specs.each { |spec| queue << spec }
  failures = Queue.new

  worker_count = [reader_fixture_workers, missing_specs.size].min
  threads = Array.new(worker_count) do
    Thread.new do
      loop do
        scenario_name, fixture_path = queue.pop(true)
        scenario_path = File.join(sdk_scenario_dir, "#{scenario_name}.cs")
        FileUtils.touch(fixture_path)

        stdout, stderr, status = Open3.capture3(
          "dotnet", sdk_runner_dll, scenario_path, fixture_path
        )

        next if status.success?

        FileUtils.rm_f(fixture_path)
        message = stderr.to_s.strip.empty? ? stdout : stderr
        failures << "Failed to generate reader fixture #{scenario_name}: #{message}"
      rescue ThreadError
        break
      end
    end
  end

  threads.each(&:join)
  next if failures.empty?

  raise failures.pop
end

# Runs test files through test-unit's own runner rather than Rake::TestTask.
# Rake::TestTask's loader requires the files itself and hands test-unit no
# paths, so `--parallel=process` workers would start with nothing to load.
# Worker processes, unlike threads, are not serialized by the GVL, which the
# CPU-bound suites (test:rbs, test:pbt) need to use more than one core.
# TEST_PARALLEL=thread restores thread workers; TEST (comma-separated globs)
# and TESTOPTS (extra test-unit options) work as they did with Rake::TestTask.
def run_test_unit(test_files)
  files = ENV["TEST"] ? FileList[ENV["TEST"].split(",")] : test_files
  workers = ENV.fetch("TEST_WORKERS", Etc.nprocessors)
  parallel = ENV.fetch("TEST_PARALLEL", "process")
  # Workers store coverage under per-process names (see test_helper_simplecov.rb),
  # so results left by an earlier run would otherwise be merged into this one.
  FileUtils.rm_f(File.expand_path("coverage/.resultset.json", __dir__)) if ENV["COVERAGE"] == "1" || ENV["CI"] == "true"
  runner = 'ENV["XLSXRB_TEST_MAIN_PID"] = Process.pid.to_s; require "test/unit"; exit Test::Unit::AutoRunner.run(true, nil, ARGV)'
  # RUBYOPT carries -w (Rake::TestTask's default) into the worker processes too.
  sh(
    { "RUBYOPT" => "#{ENV.fetch("RUBYOPT", "")} -w".strip },
    FileUtils::RUBY, "-e", runner, "--",
    "-Ilib#{File::PATH_SEPARATOR}test", "--collector=load", "--parallel=#{parallel}", "--n-workers=#{workers}",
    *ENV.fetch("TESTOPTS", "").split, *files
  )
end

# Returns the test files of the shard that +shard+ names, such as "1/2". The largest files are divided
# first, each to the shard that has the least so far, so the shards take about the same time.
def test_shard(files, shard)
  index, count = shard.split("/").map { |number| Integer(number, 10) }
  raise "A shard is given as 1/2, got #{shard}" unless count && index.between?(1, count)

  shards = Array.new(count) { [] }
  files.sort_by { |file| [-File.size(file), file] }.each { |file| shards.min_by { |one| one.sum { |member| File.size(member) } } << file }
  shards[index - 1]
end

desc "Run tests"
task test: :ensure_reader_fixtures do
  files = FileList["test/xlsxrb/**/*_test.rb", "test/ooxml/**/*_test.rb", "test/*_test.rb", "test/contract/**/*_test.rb"]
  run_test_unit(ENV["TEST_SHARD"] ? test_shard(files, ENV["TEST_SHARD"]) : files)
end

namespace :test do
  desc "Run tests with runtime type checking enabled (RBS_TEST=1); TEST_SHARD=1/2 runs one shard of them"
  task :rbs do
    ENV["RBS_TEST"] = "1"
    Rake::Task["test"].invoke
  end

  desc "Run tests for unit"
  task :unit do
    run_test_unit(FileList["test/xlsxrb/**/*_test.rb", "test/ooxml/**/*_test.rb", "test/*_test.rb"])
  end

  desc "Run tests for contract"
  task :contract do
    run_test_unit(FileList["test/contract/**/*_test.rb"])
  end

  desc "Run property-based tests (PBT)"
  task :pbt do
    run_test_unit(FileList["test/pbt/**/*_test.rb"])
  end

  desc "Run memory and performance tests"
  Rake::TestTask.new(:performance) do |t|
    t.libs << "test"
    t.libs << "lib"
    t.test_files = FileList["test/performance/**/*_test.rb"]
  end
  desc "Alias for test:performance"
  task perf: :performance

  Rake::TestTask.new(:e2e) do |t|
    t.libs << "test"
    t.libs << "lib"
    t.test_files = FileList["test/e2e/**/*_test.rb"]
    workers = ENV.fetch("TEST_WORKERS", Etc.nprocessors)
    t.options = "--parallel --n-workers=#{workers}"
  end

  Rake::TestTask.new(:visual) do |t|
    t.libs << "test"
    t.libs << "lib"
    t.test_files = FileList["test/visual/**/*_test.rb"]
    workers = ENV.fetch("TEST_WORKERS", Etc.nprocessors)
    t.options = "--parallel --n-workers=#{workers}"
  end

  namespace :fixtures do
    namespace :reader do
      desc "Generate reader fixture XLSX files from SDK scenarios"
      task generate: :ensure_reader_fixtures

      desc "Remove generated reader fixture XLSX files"
      task :clean do
        FileUtils.rm_rf(reader_fixture_dir)
      end
    end
  end
end

namespace :benchmark do
  desc "Run hot-path microbenchmarks with benchmark-ips"
  task :ips do
    ruby "benchmark/micro_ips.rb"
  end
end

task "test:e2e" => %i[build_sdk_runner ensure_reader_fixtures]

require "rubocop/rake_task"

RuboCop::RakeTask.new

require "bundler/audit/task"
Bundler::Audit::Task.new

task default: %i[bundle:audit rubocop typecheck test]

namespace :visual do
  desc "Generate docs/visual/ README.md explanation gallery"
  task :gallery do
    require_relative "test/visual/support/gallery_generator"
    Xlsxrb::Visual::GalleryGenerator.generate
  end

  desc "Generate / update VRT baselines in test/visual/baselines/"
  task :baseline do
    require_relative "test/visual/support/renderer"
    require "securerandom"
    examples = Dir.glob(File.expand_path("examples/visual/*.rb", __dir__))
    baselines_dir = File.expand_path("test/visual/baselines", __dir__)

    FileUtils.rm_rf(baselines_dir)
    FileUtils.mkdir_p(baselines_dir)

    examples.each do |example_path|
      name = File.basename(example_path, ".rb")
      puts "Generating baseline for #{name}..."

      example_tmp_dir = File.join(Dir.tmpdir, "xlsxrb_baselines_build_#{name}_#{SecureRandom.hex(4)}")
      FileUtils.mkdir_p(example_tmp_dir)

      xlsx_path = File.join(example_tmp_dir, "#{name}.xlsx")
      system("ruby", "-Ilib", example_path, xlsx_path)

      dest_dir = File.join(baselines_dir, name)
      begin
        Xlsxrb::Visual::Renderer.render(xlsx_path, dest_dir)
      ensure
        FileUtils.rm_rf(example_tmp_dir)
      end
    end
    puts "Baselines generated successfully."
  end
end

RUBY_WASM_VERSION = "2.10.1"

desc "Build custom packed ruby.wasm from staging bundle"
task :wasm do
  # The Gemfile leaves ruby_wasm out on Ruby 4.1.
  abort "rake wasm runs on Ruby 4.0: ruby_wasm has no built gem for Ruby #{RUBY_VERSION}." unless RUBY_VERSION < "4.1"

  original_wasm_cache = File.expand_path("tmp/test_env/ruby-#{RUBY_WASM_VERSION}.wasm", __dir__)
  packed_wasm_path = File.expand_path("docs/wasm/ruby.wasm", __dir__)
  wasm_bundle_dir = File.expand_path("tmp/wasm_bundle", __dir__)
  bundle_assets_dir = File.expand_path("docs/wasm/bundle_assets", __dir__)

  # 1. Download original base Wasm if not cached locally
  unless File.exist?(original_wasm_cache)
    puts "Downloading original ruby.wasm for caching..."
    require "open-uri"
    wasm_url = "https://cdn.jsdelivr.net/npm/@ruby/4.0-wasm-wasi@#{RUBY_WASM_VERSION}/dist/ruby.wasm"
    FileUtils.mkdir_p(File.dirname(original_wasm_cache))
    # rubocop:disable Security/Open
    URI.open(wasm_url) do |stream|
      File.open(original_wasm_cache, "wb") do |file|
        IO.copy_stream(stream, file)
      end
    end
    # rubocop:enable Security/Open
    puts "Original ruby.wasm cached successfully."
  end

  # 2. Recreate and populate the staging bundle directories
  FileUtils.rm_rf(wasm_bundle_dir)
  FileUtils.rm_rf(bundle_assets_dir)
  FileUtils.mkdir_p(wasm_bundle_dir)
  FileUtils.mkdir_p(bundle_assets_dir)

  # A. Write custom static stubs and gateways dynamically
  File.write(File.join(bundle_assets_dir, "openssl.rb"), "# frozen_string_literal: true\n")
  time_rb_path = $LOAD_PATH.lazy.map { |p| File.join(p, "time.rb") }.find { |f| File.exist?(f) }
  FileUtils.cp(time_rb_path, bundle_assets_dir) if time_rb_path

  # Gateway for REXML
  File.write(File.join(bundle_assets_dir, "rexml.rb"), "# frozen_string_literal: true\nrequire \"rexml/rexml\"\n")

  # Resolve and copy host's rexml files
  rexml_spec_path = $LOAD_PATH.find { |p| File.exist?(File.join(p, "rexml/rexml.rb")) }
  FileUtils.cp_r(File.join(rexml_spec_path, "rexml"), bundle_assets_dir) if rexml_spec_path

  # Gateway for strscan
  File.write(File.join(bundle_assets_dir, "strscan.rb"), <<~RUBY)
    # frozen_string_literal: true
    begin
      require "strscan.so"
    rescue LoadError
    end
    require "strscan/strscan"
  RUBY

  # Resolve and copy host's strscan files
  strscan_spec_path = $LOAD_PATH.find { |p| File.exist?(File.join(p, "strscan/strscan.rb")) }
  if strscan_spec_path
    FileUtils.mkdir_p(File.join(bundle_assets_dir, "strscan"))
    FileUtils.cp(File.join(strscan_spec_path, "strscan/strscan.rb"), File.join(bundle_assets_dir, "strscan/strscan.rb"))
  end

  # B. Copy necessary standard libraries dynamically from host's $LOAD_PATH
  stdlib_files = [
    "date.rb", "delegate.rb", "forwardable.rb", "securerandom.rb",
    "random/formatter.rb", "set.rb", "tempfile.rb", "tmpdir.rb", "fileutils.rb",
    "pp.rb", "prettyprint.rb", "unicode_normalize/normalize.rb", "unicode_normalize/tables.rb"
  ]
  stdlib_files.each do |name|
    path = $LOAD_PATH.find { |p| File.exist?(File.join(p, name)) }
    next unless path

    dest_path = File.join(bundle_assets_dir, name)
    FileUtils.mkdir_p(File.dirname(dest_path))
    FileUtils.cp(File.join(path, name), dest_path)
  end

  # C. Patch tmpdir.rb to automatically create /tmp in Wasm virtual filesystem (since Wasm has no writable /tmp by default)
  tmpdir_path = File.join(bundle_assets_dir, "tmpdir.rb")
  if File.exist?(tmpdir_path)
    File.open(tmpdir_path, "a") do |f|
      f.puts "\nclass Dir\n  def self.tmpdir\n    Dir.mkdir(\"/tmp\") rescue nil unless File.directory?(\"/tmp\")\n    \"/tmp\"\n  end\nend\n"
    end
  end

  # D. Copy everything from bundle_assets_dir to wasm_bundle_dir
  FileUtils.cp_r(File.join(bundle_assets_dir, "."), wasm_bundle_dir)

  # E. Copy latest xlsxrb implementation files from lib/
  FileUtils.cp(File.expand_path("lib/xlsxrb.rb", __dir__), File.join(wasm_bundle_dir, "xlsxrb.rb"))
  FileUtils.cp_r(File.expand_path("lib/xlsxrb", __dir__), wasm_bundle_dir)

  # 3. Compile custom ruby.wasm packaging staging libs
  FileUtils.mkdir_p(File.dirname(packed_wasm_path))
  puts "Building packed ruby.wasm from staging bundle..."
  cmd = "bundle exec rbwasm pack #{original_wasm_cache} --dir #{wasm_bundle_dir}::/usr/local/lib/ruby/site_ruby -o #{packed_wasm_path}"
  puts "Executing: #{cmd}"
  raise "Failed to build packed ruby.wasm using rbwasm pack!" unless system(cmd)
end

def download_file(url, dest)
  # Check if the file exists and is not a tiny placeholder/error document
  return if File.exist?(dest) && File.size(dest) > 1024

  puts "Downloading #{url} to #{dest}..."
  FileUtils.mkdir_p(File.dirname(dest))

  require "net/http"
  uri = URI.parse(url)
  temp_dest = "#{dest}.tmp"

  begin
    Net::HTTP.start(uri.host, uri.port, use_ssl: uri.scheme == "https", open_timeout: 15, read_timeout: 90) do |http|
      request = Net::HTTP::Get.new(uri)
      # Specify User-Agent to bypass scraping prevention on CDNs and act as a normal browser
      request["User-Agent"] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
      # Force raw (identity) encoding to prevent receiving Brotli-compressed (.br) data,
      # which Ruby's Net::HTTP cannot decode automatically, leading to corrupted Wasm files.
      request["Accept-Encoding"] = "identity"

      http.request(request) do |response|
        raise "HTTP error #{response.code}: #{response.message}" if response.code.to_i != 200

        File.open(temp_dest, "wb") do |output|
          response.read_body do |chunk|
            output.write(chunk)
          end
        end
      end
    end
    # Atomic rename to prevent leaving incomplete files on failure
    File.rename(temp_dest, dest)
    puts "Downloaded successfully."

    # Dynamic Brotli Decompression if the server ignored identity encoding and sent Brotli (.br) data
    if File.exist?(dest) && File.binread(dest, 4)&.bytes == [0xCF, 0xFF, 0xFF, 0x7F]
      puts "Detected Brotli compression on #{dest}. Decompressing..."

      unpacked = "#{dest}.unpacked"
      if system("brotli -d -f -o #{unpacked} #{dest}")
        File.rename(unpacked, dest)
        puts "Decompressed #{dest} successfully."
      else
        FileUtils.rm_f(unpacked)
        raise "Failed to decompress Brotli file: #{dest}"
      end
    end
  rescue StandardError => e
    puts "Failed to download #{url}: #{e.message}"
    FileUtils.rm_f(temp_dest)
    FileUtils.rm_f(dest)
    raise "Required asset download failed. Build aborted."
  end
end

def fetch_google_fonts
  css_dest = "docs/fonts/fonts.css"
  return if File.exist?(css_dest)

  puts "Fetching and localizing Google Fonts..."
  font_url = "https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700&family=JetBrains+Mono:wght@400;500&display=swap"

  css_content = nil
  begin
    # Specify Chrome User-Agent to ensure Google Fonts returns modern and lightweight .woff2 formats
    # instead of legacy formats (like .ttf or .eot) designed for older browsers
    # rubocop:disable Security/Open
    URI.open(font_url, "User-Agent" => "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36") do |f|
      css_content = f.read
    end
    # rubocop:enable Security/Open
  rescue StandardError => e
    puts "Failed to fetch Google Fonts CSS: #{e.message}"
    return
  end

  urls = css_content.scan(%r{url\((https://fonts\.gstatic\.com/[^)]+)\)}).flatten

  urls.uniq.each do |url|
    filename = url.split("/").last
    local_path = "docs/fonts/#{filename}"
    download_file(url, local_path)
    css_content.gsub!(url, filename)
  end

  FileUtils.mkdir_p("docs/fonts")
  File.write(css_dest, css_content)
  puts "Google Fonts localized successfully."
end

desc "Fetch required external assets for offline usage"
task :fetch_assets do
  require "open-uri"
  require "fileutils"

  # Fetch Ruby WASI JS
  download_file(
    "https://cdn.jsdelivr.net/npm/@ruby/wasm-wasi@#{RUBY_WASM_VERSION}/dist/browser.umd.js",
    "docs/wasm/browser.umd.js"
  )

  # Fetch ZetaOffice Wasm
  base_zeta_url = "https://cdn.zetaoffice.net/zetaoffice_latest/"
  %w[soffice.js soffice.wasm soffice.data soffice.data.js.metadata qtloader.js].each do |file|
    download_file(base_zeta_url + file, "docs/zetaoffice/#{file}")
  end

  # Fetch a Japanese font for the Playground preview; soffice.data ships no CJK font.
  # Noto Sans CJK is licensed under the SIL Open Font License 1.1; its license is
  # published next to the font files. Download from GitHub directly, pinned to the
  # commit of the Sans2.004 tag: jsDelivr answers 404 for some files of this
  # repository (it lists only LICENSE for the tag) and caches that answer.
  noto_cjk_url = "https://raw.githubusercontent.com/notofonts/noto-cjk/523d033d6cb47f4a80c58a35753646f5c3608a78/"
  %w[Regular Bold].each do |weight|
    download_file("#{noto_cjk_url}Sans/SubsetOTF/JP/NotoSansJP-#{weight}.otf", "docs/fonts/NotoSansJP-#{weight}.otf")
  end
  download_file("#{noto_cjk_url}LICENSE", "docs/fonts/NotoSansJP-LICENSE.txt")

  # Fetch and localize Google Fonts
  fetch_google_fonts
end

desc "Generate RDoc documentation including Visual Gallery"
task doc: %i[wasm fetch_assets] do
  FileUtils.rm_rf("doc")

  # RDoc コマンドを実行 (--exclude を指定して docs 配下のプレビュー用アセットの誤パースを回避)
  sh "bundle exec rdoc --op doc " \
     "--exclude 'docs/coi-serviceworker\\.js' " \
     "--exclude 'docs/zeta\\.js' " \
     "--exclude 'docs/office_thread\\.js' " \
     "--exclude 'docs/preview\\.html' " \
     "--title 'xlsxrb Documentation' --main README.md README.md CHANGELOG.md CODE_OF_CONDUCT.md docs/*.md \"docs/visual/VisualGallery.md\" lib/"

  # Copy visual gallery images and files so they are available in RDoc output
  FileUtils.mkdir_p("doc/test/visual/baselines")
  FileUtils.mkdir_p("doc/test/visual/support/illustrations")
  FileUtils.cp_r(Dir.glob("test/visual/baselines/*"), "doc/test/visual/baselines")
  FileUtils.cp_r(Dir.glob("test/visual/support/illustrations/*.png"), "doc/test/visual/support/illustrations")

  require_relative "test/visual/support/gallery_generator"
  Xlsxrb::Visual::GalleryGenerator.build_doc_assets(doc_visual_dir: "doc/docs/visual")
  Xlsxrb::Visual::GalleryGenerator.build_playground_catalog("doc/playground_examples.json")

  FileUtils.mkdir_p("doc/docs/assets")
  FileUtils.cp_r(Dir.glob("docs/assets/*"), "doc/docs/assets")

  # Alias index.html as README_md.html for links referencing README.md
  FileUtils.cp("doc/index.html", "doc/README_md.html") if File.exist?("doc/index.html")

  # --- WebAssembly Playground Integration ---
  puts "Integrating WebAssembly Playground..."

  # Copy playground helper assets and custom Wasm binary to doc directory
  FileUtils.mkdir_p("doc/css")
  FileUtils.mkdir_p("doc/js")
  FileUtils.mkdir_p("doc/wasm")
  FileUtils.mkdir_p("doc/zetaoffice")
  FileUtils.mkdir_p("doc/fonts")

  FileUtils.cp("docs/wasm/wasm_doc_helper.js", "doc/js/wasm_doc_helper.js")
  FileUtils.cp("docs/wasm/wasm_doc_helper.css", "doc/css/wasm_doc_helper.css")
  FileUtils.cp("docs/wasm/ruby.wasm", "doc/wasm/ruby.wasm")
  FileUtils.cp("docs/wasm/browser.umd.js", "doc/wasm/browser.umd.js")
  FileUtils.cp_r(Dir.glob("docs/zetaoffice/*"), "doc/zetaoffice")
  FileUtils.cp_r(Dir.glob("docs/fonts/*"), "doc/fonts")

  # Copy LibreOffice Wasm Preview assets to doc directory
  FileUtils.cp("docs/preview.html", "doc/preview.html")
  FileUtils.cp("docs/coi-serviceworker.js", "doc/coi-serviceworker.js")
  FileUtils.cp("docs/zeta.js", "doc/zeta.js")
  FileUtils.cp("docs/office_thread.js", "doc/office_thread.js")

  # --- Documentation Usability & Unified Layout Post-Processing ---
  puts "Applying documentation usability enhancements and unified layout..."

  # 1. Enrich Search Index with Pages, Guides, and Live Playground
  search_data_path = "doc/js/search_data.js"
  if File.exist?(search_data_path)
    search_js = File.read(search_data_path, encoding: Encoding::UTF_8)
    if search_js =~ /\Avar search_data = (\{.*\});?\z/m
      begin
        require "json"
        data = JSON.parse(Regexp.last_match(1))
        pages_to_add = [
          {
            "name" => "Visual Gallery",
            "full_name" => "Visual Examples Gallery",
            "type" => "page",
            "path" => "docs/visual/VisualGallery_md.html",
            "snippet" => "<p>Interactive gallery showcasing xlsxrb DSL usage side-by-side with visual LibreOffice Calc rendering, charts, tables, and styles.</p>"
          },
          {
            "name" => "Live Playground",
            "full_name" => "WebAssembly Live Playground",
            "type" => "page",
            "path" => "preview.html",
            "snippet" => "<p>In-browser Ruby Wasm workspace with live LibreOffice spreadsheet preview and instant XLSX download.</p>"
          },
          {
            "name" => "Architecture",
            "full_name" => "Xlsxrb Architecture & Design",
            "type" => "page",
            "path" => "docs/ARCHITECTURE_md.html",
            "snippet" => "<p>Multi-layered architecture separating low-level OpenXML specifications from high-level idiomatic Ruby DSL.</p>"
          },
          {
            "name" => "Development Guide",
            "full_name" => "Development & Contributing Guide",
            "type" => "page",
            "path" => "docs/DEVELOPMENT_md.html",
            "snippet" => "<p>Local setup, Dev Container workflows, test commands, and quality verification standards.</p>"
          },
          {
            "name" => "Mutation Testing",
            "full_name" => "Mutation Testing Rigor",
            "type" => "page",
            "path" => "docs/MUTATION_TESTING_md.html",
            "snippet" => "<p>100% mutation kill rate policy and mutant remediation workflows for pure coordinate and element algorithms.</p>"
          },
          {
            "name" => "Peer Libraries",
            "full_name" => "Peer Library Comparison",
            "type" => "page",
            "path" => "docs/PEER_LIBRARIES_md.html",
            "snippet" => "<p>Comparison of architecture, features, memory footprints, and performance with roo, creek, caxlsx, and rubyXL.</p>"
          },
          {
            "name" => "QA Agents Playbook",
            "full_name" => "QA Agents Playbook",
            "type" => "page",
            "path" => "docs/QA_AGENTS_md.html",
            "snippet" => "<p>Guidelines and playbooks for autonomous coding agents contributing to xlsxrb.</p>"
          },
          {
            "name" => "Quality Assurance",
            "full_name" => "Quality Assurance Specification",
            "type" => "page",
            "path" => "docs/QUALITY_ASSURANCE_md.html",
            "snippet" => "<p>Static analysis, Steep type checking, schema compliance, and memory stability standards.</p>"
          },
          {
            "name" => "Specification Sources",
            "full_name" => "Specification Sources & Index",
            "type" => "page",
            "path" => "docs/SPEC_SOURCES_md.html",
            "snippet" => "<p>ISO/IEC 29500 (ECMA-376) and MS-OFFCRYPTO specification sources and reference mapping.</p>"
          },
          {
            "name" => "Upgrading to 0.2.0",
            "full_name" => "Upgrading from 0.1.x to 0.2.0",
            "type" => "page",
            "path" => "docs/UPGRADING-0_2_md.html",
            "snippet" => "<p>Removed 0.1.x APIs, replacements, and changed defaults in 0.2.0.</p>"
          },
          {
            "name" => "Upgrading to 0.3.0",
            "full_name" => "Upgrading from 0.2.x to 0.3.0",
            "type" => "page",
            "path" => "docs/UPGRADING-0_3_md.html",
            "snippet" => "<p>Calls removed or changed in 0.3.0, their replacements, and the changes without warnings.</p>"
          },
          {
            "name" => "Upgrading to 0.4.0",
            "full_name" => "Upgrading from 0.3.x to 0.4.0",
            "type" => "page",
            "path" => "docs/UPGRADING-0_4_md.html",
            "snippet" => "<p>Calls removed or changed in 0.4.0, their replacements, and the changes without warnings.</p>"
          },
          {
            "name" => "Upgrading to 0.5.0",
            "full_name" => "Upgrading from 0.4.x to 0.5.0",
            "type" => "page",
            "path" => "docs/UPGRADING-0_5_md.html",
            "snippet" => "<p>Calls that raise, names that were removed, and results that changed in 0.5.0.</p>"
          },
          {
            "name" => "Changelog",
            "full_name" => "Release Changelog",
            "type" => "page",
            "path" => "CHANGELOG_md.html",
            "snippet" => "<p>Notable changes and release history for xlsxrb releases.</p>"
          }
        ]
        data["index"] = pages_to_add + (data["index"] || [])
        File.write(search_data_path, "var search_data = #{JSON.generate(data)};")
      rescue StandardError => e
        warn "Could not update search_data.js: #{e.message}"
      end
    end
  end

  # Page Title Mapping for clean, human-friendly Title Case
  page_titles = {
    "ARCHITECTURE" => "Architecture",
    "DEVELOPMENT" => "Development Guide",
    "MUTATION_TESTING" => "Mutation Testing",
    "PEER_LIBRARIES" => "Peer Libraries",
    "QA_AGENTS" => "QA Agents Playbook",
    "QUALITY_ASSURANCE" => "Quality Assurance",
    "SPEC_SOURCES" => "Specification Sources",
    "UPGRADING-0.2" => "Upgrading to 0.2.0",
    "UPGRADING-0.3" => "Upgrading to 0.3.0",
    "UPGRADING-0.4" => "Upgrading to 0.4.0",
    "UPGRADING-0.5" => "Upgrading to 0.5.0",
    "VisualGallery" => "Visual Gallery",
    "CHANGELOG" => "Changelog",
    "CODE_OF_CONDUCT" => "Code of Conduct"
  }.freeze

  # 2. Inject stylesheet, javascript loading tags, unified header, and polished sidebar
  Dir.glob("doc/**/*.html").each do |html_path|
    next if File.basename(html_path) == "preview.html"

    html_content = File.read(html_path, encoding: Encoding::UTF_8)
    depth = html_path.sub(%r{\Adoc/}, "").count("/")
    rel_prefix = "../" * depth

    prefix_script = %(<script>window.rdoc_rel_prefix = "#{rel_prefix}";</script>)
    coi_tag = %(<script src="#{rel_prefix}coi-serviceworker.js"></script>)
    js_tag = %(<script src="#{rel_prefix}js/wasm_doc_helper.js" defer></script>)
    css_tag = %(<link href="#{rel_prefix}css/wasm_doc_helper.css" rel="stylesheet">)

    # Rewrite any ../preview.html links so they correctly point to root preview.html from nested RDoc directories
    html_content.gsub!(%r{href="(?:\.\./)+preview\.html}, %(href="#{rel_prefix}preview.html))

    # Clean up internal type annotations polluting module/class docstrings
    html_content.gsub!(%r{<p>\s*rbs_inline:\s*enabled\s*</p>\s*}i, "")
    html_content.gsub!(%r{<p>\s*@api\s+public\s*</p>\s*}i, "")

    # Link relative Xlsxrb namespace type names (Elements::*, Ooxml::*) inside RDoc 8 RBS signature blocks
    html_content.gsub!(%r{(<pre class="method-type-signature"><code>)(.*?)(</code></pre>)}m) do
      prefix = Regexp.last_match(1)
      inner = Regexp.last_match(2)
      suffix = Regexp.last_match(3)
      linked_inner = inner.split(%r{(<a\b[^>]*>.*?</a>)}m).map do |segment|
        if segment.start_with?("<a")
          segment
        else
          segment.gsub(/\b(?:Elements|Ooxml)::[A-Z]\w*(?:::[A-Z]\w*)*/) do |type_name|
            rel_doc_path = "#{type_name.gsub("::", "/")}.html"
            if File.exist?(File.join("doc/Xlsxrb", rel_doc_path))
              %(<a href="#{rel_prefix}Xlsxrb/#{rel_doc_path}" class="rbs-type">#{type_name}</a>)
            else
              type_name
            end
          end
        end
      end.join
      "#{prefix}#{linked_inner}#{suffix}"
    end

    # Clean up screaming all-caps page titles
    page_titles.each do |raw_title, friendly_title|
      html_content.gsub!(%r{<title>#{raw_title} - xlsxrb Documentation</title>}, "<title>#{friendly_title} - xlsxrb Documentation</title>")
    end

    # Transform Markdown callouts ([!TIP], [!NOTE], [!WARNING]) to styled banner elements with inline SVGs
    tip_svg = %(<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align: middle; margin-right: 6px;" aria-hidden="true"><path d="M9 18h6"></path><path d="M10 22h4"></path><path d="M15.09 14c.18-.98.65-1.74 1.41-2.5A4.65 4.65 0 0 0 18 8 6 6 0 0 0 6 8c0 1 .23 2.23 1.5 3.5A4.61 4.61 0 0 1 8.91 14"></path></svg>)
    note_svg = %(<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align: middle; margin-right: 6px;" aria-hidden="true"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="16" x2="12" y2="12"></line><line x1="12" y1="8" x2="12.01" y2="8"></line></svg>)
    warn_svg = %(<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align: middle; margin-right: 6px;" aria-hidden="true"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"></path><line x1="12" y1="9" x2="12" y2="13"></line><line x1="12" y1="17" x2="12.01" y2="17"></line></svg>)

    html_content.gsub!(%r{<blockquote>\s*<p>\[!TIP\]\s*(.*?)</p>\s*</blockquote>}m) do
      %(<div class="doc-callout doc-callout-tip">#{tip_svg}#{Regexp.last_match(1)}</div>)
    end
    html_content.gsub!(%r{<blockquote>\s*<p>\[!NOTE\]\s*(.*?)</p>\s*</blockquote>}m) do
      %(<div class="doc-callout doc-callout-note">#{note_svg}#{Regexp.last_match(1)}</div>)
    end
    html_content.gsub!(%r{<blockquote>\s*<p>\[!WARNING\]\s*(.*?)</p>\s*</blockquote>}m) do
      %(<div class="doc-callout doc-callout-warning">#{warn_svg}#{Regexp.last_match(1)}</div>)
    end
    html_content.gsub!(%r{<p>\[!TIP\]\s*(.*?)</p>}m) do
      %(<div class="doc-callout doc-callout-tip">#{tip_svg}#{Regexp.last_match(1)}</div>)
    end
    html_content.gsub!(%r{<p>\[!NOTE\]\s*(.*?)</p>}m) do
      %(<div class="doc-callout doc-callout-note">#{note_svg}#{Regexp.last_match(1)}</div>)
    end
    html_content.gsub!(%r{<p>\[!WARNING\]\s*(.*?)</p>}m) do
      %(<div class="doc-callout doc-callout-warning">#{warn_svg}#{Regexp.last_match(1)}</div>)
    end

    # Replace table checkmark / cross emojis with styled text badges
    html_content.gsub!("<td>✅</td>", %(<td align="center"><span style="color:#16a34a;font-weight:700;font-size:1.05rem;">✓</span></td>))
    html_content.gsub!("<td>❌</td>", %(<td align="center"><span style="color:#dc2626;font-weight:700;font-size:0.95rem;">✕</span></td>))

    # Replace emoji buttons with crisp, high-resolution SVG icons (prevents missing font square boxes)
    html_content.gsub!(
      %r{<span aria-hidden="true">🔍</span>},
      %(<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="11" cy="11" r="8"></circle><line x1="21" y1="21" x2="16.65" y2="16.65"></line></svg>)
    )
    html_content.gsub!(
      %r{<span class="theme-toggle-icon" aria-hidden="true">🌙</span>},
      %(<svg class="theme-toggle-icon" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"></path></svg>)
    )

    # Determine current context for header navigation active states
    is_gallery = html_path.include?("VisualGallery")
    is_doc_home = ["doc/index.html", "doc/README_md.html"].include?(html_path)
    is_guide = html_path.include?("doc/docs/") && !is_gallery
    is_api = html_path.include?("Xlsxrb") || html_path.include?("RubyLsp")

    # Style gallery playground links cleanly without broken emoji glyph
    play_svg = %(<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="vertical-align: middle; margin-right: 6px;"><polygon points="5 3 19 12 5 21 5 3"></polygon></svg>)

    if is_gallery
      html_content.gsub!(%r{(?:\.\./)+test/visual/baselines/([^/]+)/page-(\d+)\.png}, 'images/\1_page-\2.png')
      html_content.gsub!(%r{(?:\.\./)+test/visual/support/illustrations/([^"]+)_page-2\.png}, 'images/\1_illustration.png')

      html_content.gsub!(%r{<p><a href="([^"]*preview\.html\?example=([a-z0-9_]+))">👉\s*Run and edit in Live Playground</a></p>}) do
        url = Regexp.last_match(1)
        play_btn = %(<a href="#{url}" class="gallery-playground-link">#{play_svg}Run and edit in Live Playground</a>)
        %(<div class="gallery-detail-actions">#{play_btn}</div>)
      end
    end

    html_content.gsub!(
      %r{<p><a href="([^"]*preview\.html[^"]*)">👉\s*Run and edit in Live Playground</a></p>},
      %(<p><a href="\\1" class="gallery-playground-link">#{play_svg}Run and edit in Live Playground</a></p>)
    )

    section_subtitle = if is_gallery
                         "Visual Gallery"
                       elsif is_guide
                         basename = File.basename(html_path, ".html").sub(/_md\z/, "")
                         page_titles[basename] || "Guide"
                       elsif is_api
                         "API Reference"
                       else
                         "Documentation"
                       end

    # Replace top-navbar with the unified, harmonized navigation header
    unified_header = <<~HTML.strip
      <header class="top-navbar">
        <div class="navbar-left">
          <a href="#{rel_prefix}index.html" class="navbar-brand">xlsxrb</a>
          <span class="navbar-separator">/</span>
          <span class="navbar-title">#{section_subtitle}</span>
          <nav class="navbar-nav">
            <a href="#{rel_prefix}index.html" class="nav-link #{"active" if is_doc_home || (is_api && !is_gallery)}">Documentation</a>
            <a href="#{rel_prefix}docs/visual/VisualGallery_md.html" class="nav-link #{"active" if is_gallery}">Visual Gallery</a>
            <a href="#{rel_prefix}preview.html" class="nav-link">Live Playground</a>
            <a href="https://github.com/niku/xlsxrb" class="nav-link nav-link-github" target="_blank" rel="noopener">GitHub</a>
          </nav>
        </div>

        <div class="navbar-right">
          <div class="navbar-search navbar-search-desktop" role="search">
            <form action="#" method="get" accept-charset="utf-8">
              <input id="search-field" role="combobox" aria-label="Search"
                     aria-autocomplete="list" aria-controls="search-results-desktop"
                     type="text" name="search" placeholder="Search (/) classes, guides, methods..."
                     spellcheck="false" autocomplete="off"
                     title="Type to search, Up and Down to navigate, Enter to load">
              <ul id="search-results-desktop" aria-label="Search Results"
                  aria-busy="false" aria-expanded="false"
                  aria-atomic="false" class="initially-hidden search-results"></ul>
            </form>
          </div>

          <button id="search-toggle" class="navbar-search-mobile" aria-label="Open search" type="button">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="11" cy="11" r="8"></circle><line x1="21" y1="21" x2="16.65" y2="16.65"></line></svg>
          </button>

          <button id="theme-toggle" class="theme-toggle" aria-label="Switch theme" type="button">
            <svg class="theme-toggle-icon" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"></path></svg>
          </button>
        </div>
      </header>
    HTML

    html_content.sub!(%r{<header class="top-navbar">.*?</header>}m, unified_header)

    # Replace raw RDoc fileindex-section with clean, discoverable Pages & Guides sidebar
    featured_gallery_active = is_gallery ? " active" : ""
    gallery_svg = %(<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="nav-svg-icon" aria-hidden="true" style="vertical-align: middle; margin-right: 6px;"><circle cx="13.5" cy="6.5" r=".5" fill="currentColor"></circle><circle cx="17.5" cy="10.5" r=".5" fill="currentColor"></circle><circle cx="8.5" cy="7.5" r=".5" fill="currentColor"></circle><circle cx="6.5" cy="12.5" r=".5" fill="currentColor"></circle><path d="M12 2C6.5 2 2 6.5 2 12s4.5 10 10 10c.926 0 1.648-.746 1.648-1.688 0-.437-.18-.835-.437-1.125-.29-.289-.438-.652-.438-1.125a1.64 1.64 0 0 1 1.668-1.668h1.996c3.051 0 5.555-2.503 5.555-5.554C21.965 6.012 17.461 2 12 2z"></path></svg>)
    playground_svg = %(<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="nav-svg-icon" aria-hidden="true" style="vertical-align: middle; margin-right: 6px;"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"></polygon></svg>)

    clean_sidebar = <<~HTML.strip
      <div id="fileindex-section" class="nav-section">
        <details class="nav-section-collapsible" open>
          <summary class="nav-section-header">
            <span class="nav-section-icon">
              <svg>
                <use href="#icon-file"></use>
              </svg>
            </span>
            <span class="nav-section-title">Pages &amp; Guides</span>
            <span class="nav-section-chevron">
              <svg>
                <use href="#icon-chevron"></use>
              </svg>
            </span>
          </summary>

          <ul class="nav-list">
            <li class="nav-item-featured">
              <a href="#{rel_prefix}docs/visual/VisualGallery_md.html" class="nav-link-featured#{featured_gallery_active}">
                #{gallery_svg}Visual Gallery
              </a>
            </li>
            <li class="nav-item-featured">
              <a href="#{rel_prefix}preview.html" class="nav-link-featured">
                #{playground_svg}Live Playground
              </a>
            </li>

            <li>
              <details class="nav-section-subcollapsible" open>
                <summary class="nav-sub-summary">Guides</summary>
                <ul class="link-list">
                  <li><a href="#{rel_prefix}docs/ARCHITECTURE_md.html" class="#{"active" if html_path.include?("ARCHITECTURE")}">Architecture</a></li>
                  <li><a href="#{rel_prefix}docs/DEVELOPMENT_md.html" class="#{"active" if html_path.include?("DEVELOPMENT")}">Development Guide</a></li>
                  <li><a href="#{rel_prefix}docs/MUTATION_TESTING_md.html" class="#{"active" if html_path.include?("MUTATION_TESTING")}">Mutation Testing</a></li>
                  <li><a href="#{rel_prefix}docs/PEER_LIBRARIES_md.html" class="#{"active" if html_path.include?("PEER_LIBRARIES")}">Peer Libraries</a></li>
                  <li><a href="#{rel_prefix}docs/QA_AGENTS_md.html" class="#{"active" if html_path.include?("QA_AGENTS")}">QA Agents Playbook</a></li>
                  <li><a href="#{rel_prefix}docs/QUALITY_ASSURANCE_md.html" class="#{"active" if html_path.include?("QUALITY_ASSURANCE")}">Quality Assurance</a></li>
                  <li><a href="#{rel_prefix}docs/SPEC_SOURCES_md.html" class="#{"active" if html_path.include?("SPEC_SOURCES")}">Specification Sources</a></li>
                </ul>
              </details>
            </li>

            <li><a href="#{rel_prefix}CHANGELOG_md.html" class="#{"active" if html_path.include?("CHANGELOG")}">Changelog</a></li>
            <li><a href="#{rel_prefix}CODE_OF_CONDUCT_md.html" class="#{"active" if html_path.include?("CODE_OF_CONDUCT")}">Code of Conduct</a></li>
          </ul>
        </details>
      </div>
    HTML

    html_content.sub!(%r{<div id="fileindex-section" class="nav-section">.*?</details>\s*</div>}m, clean_sidebar)

    if html_content.include?("<body")
      tags = "#{coi_tag}\n#{prefix_script}\n#{js_tag}\n#{css_tag}\n<body"
      html_content = html_content.sub("<body", tags)
    end
    File.write(html_path, html_content)
  end
  # Validate generated doc assets
  puts "Validating generated documentation assets..."
  required_assets = [
    { path: "doc/preview.html", min_size: 1_000 },
    { path: "doc/playground_examples.json", min_size: 10_000 },
    { path: "doc/coi-serviceworker.js", min_size: 500 },
    { path: "doc/wasm/ruby.wasm", min_size: 1_000_000, magic: "\x00asm" },
    { path: "doc/zetaoffice/soffice.wasm", min_size: 10_000_000, magic: "\x00asm" },
    { path: "doc/zetaoffice/soffice.data", min_size: 10_000_000, magic: "PK\x03\x04" }
  ]

  required_assets.each do |asset|
    file_path = File.expand_path(asset[:path], __dir__)
    raise "Doc asset missing: #{asset[:path]}" unless File.exist?(file_path)

    size = File.size(file_path)
    raise "Doc asset truncated: #{asset[:path]} is only #{size} bytes (expected >= #{asset[:min_size]})" if size < asset[:min_size]

    if asset[:magic]
      actual_magic = File.binread(file_path, asset[:magic].bytesize)
      raise "Doc asset corrupted: #{asset[:path]} magic bytes mismatch (expected #{asset[:magic].inspect}, got #{actual_magic.inspect})" if actual_magic != asset[:magic]
    end
  end
  puts "Generated documentation assets validated successfully!"

  puts "WebAssembly Playground integrated successfully!"
  puts "RDoc documentation generated successfully at doc/"
end

namespace :doc do
  desc "Verify documentation assets and server response headers"
  task check: :doc do
    puts "Verifying documentation server response headers..."
    require "webrick"
    require "net/http"

    server = WEBrick::HTTPServer.new(
      Port: 0,
      DocumentRoot: File.expand_path("doc", __dir__),
      Logger: WEBrick::Log.new(nil, WEBrick::BasicLog::WARN),
      AccessLog: [],
      RequestCallback: lambda { |_req, res|
        res["Cross-Origin-Opener-Policy"] = "same-origin"
        res["Cross-Origin-Embedder-Policy"] = "require-corp"
        res["Cross-Origin-Resource-Policy"] = "cross-origin"
      }
    )

    port = server.config[:Port]
    server_thread = Thread.new { server.start }

    begin
      checks = [
        { path: "/preview.html", expected_status: 200, content_type: %r{\Atext/html}, magic: "<!DOCTYPE html" },
        { path: "/playground_examples.json", expected_status: 200, content_type: %r{\Aapplication/json} },
        { path: "/wasm/ruby.wasm", expected_status: 200, content_type: %r{\Aapplication/wasm}, magic: "\x00asm" },
        { path: "/zetaoffice/soffice.wasm", expected_status: 200, content_type: %r{\Aapplication/wasm}, magic: "\x00asm" },
        { path: "/zetaoffice/soffice.data", expected_status: 200, content_type: %r{\Aapplication/octet-stream}, magic: "PK\x03\x04" },
        { path: "/coi-serviceworker.js", expected_status: 200, content_type: %r{\A(?:application|text)/javascript} },
        { path: "/fonts/NotoSansJP-Regular.otf", expected_status: 200, magic: "OTTO" },
        { path: "/fonts/NotoSansJP-Bold.otf", expected_status: 200, magic: "OTTO" },
        { path: "/fonts/NotoSansJP-LICENSE.txt", expected_status: 200, content_type: %r{\Atext/plain} }
      ]

      checks.each do |c|
        uri = URI("http://127.0.0.1:#{port}#{c[:path]}")
        req = Net::HTTP::Get.new(uri)
        req["Connection"] = "close"
        req["Range"] = "bytes=0-1023"

        res = Net::HTTP.start(uri.hostname, uri.port) { |http| http.request(req) }
        expected_statuses = [c[:expected_status], 206]
        raise "Doc check failed for #{c[:path]}: expected HTTP #{expected_statuses.join("/")}, got #{res.code}" unless expected_statuses.include?(res.code.to_i)

        raise "Doc check failed for #{c[:path]}: expected Content-Type matching #{c[:content_type]}, got #{res["content-type"].inspect}" if c[:content_type] && !res["content-type"]&.match?(c[:content_type])

        raise "Doc check failed for #{c[:path]}: unexpected Content-Encoding header #{res["content-encoding"].inspect} on uncompressed asset" if res["content-encoding"]

        raise "Doc check failed for #{c[:path]}: missing Cross-Origin Isolation headers (COOP: #{res["cross-origin-opener-policy"].inspect}, COEP: #{res["cross-origin-embedder-policy"].inspect})" unless res["cross-origin-opener-policy"] == "same-origin" && res["cross-origin-embedder-policy"] == "require-corp"

        if c[:magic] && (!res.body || !res.body.start_with?(c[:magic]))
          actual = res.body ? res.body[0...c[:magic].length].inspect : "nil"
          raise "Doc check failed for #{c[:path]}: body magic bytes mismatch (expected #{c[:magic].inspect}, got #{actual})"
        end

        puts "  ✓ #{c[:path]} verified (HTTP #{res.code}, COOP/COEP, valid magic)"
      end
      puts "All documentation server checks passed!"
    ensure
      server.shutdown
      server_thread.join
    end

    # Verify RDoc 8 RBS type signature rendering and cross-links
    puts "Verifying RDoc RBS type signatures and cross-links..."
    %w[
      doc/Xlsxrb.html
      doc/Xlsxrb/WorkbookBuilder.html
      doc/Xlsxrb/WorksheetBuilder.html
      doc/Xlsxrb/StreamWriter.html
      doc/Xlsxrb/StreamSheet.html
    ].each do |rel_page|
      full_page = File.expand_path(rel_page, __dir__)
      raise "Missing API doc page: #{rel_page}" unless File.exist?(full_page)

      page_html = File.read(full_page, encoding: Encoding::UTF_8)
      raise "Missing method-type-signature in #{rel_page}" unless page_html.include?('class="method-type-signature"')
      raise "Missing rbs-type links in #{rel_page}" unless page_html.include?('class="rbs-type"')
      raise "Leaked rbs_inline marker in #{rel_page}" if page_html.include?("rbs_inline: enabled")
    end

    root_api_html = File.read(File.expand_path("doc/Xlsxrb.html", __dir__), encoding: Encoding::UTF_8)
    raise "Expected resolved Elements/Workbook rbs-type link in doc/Xlsxrb.html" unless root_api_html.include?('href="Xlsxrb/Elements/Workbook.html" class="rbs-type"')

    rbs_link_count = 0
    (Dir.glob(File.expand_path("doc/Xlsxrb*.html", __dir__)) + Dir.glob(File.expand_path("doc/Xlsxrb/**/*.html", __dir__))).each do |page_path|
      page_html = File.read(page_path, encoding: Encoding::UTF_8)
      page_html.scan(/<a href="([^"]+)" class="rbs-type">/).each do |href,|
        target = File.expand_path(href.split("#").first, File.dirname(page_path))
        raise "Broken rbs-type link #{href} in #{page_path}" unless File.exist?(target)

        rbs_link_count += 1
      end
    end
    raise "No rbs-type links verified across API docs" unless rbs_link_count.positive?

    puts "  ✓ RBS type signatures and #{rbs_link_count} rbs-type links verified!"

    # Verify Visual Gallery image references (images/*.png)
    puts "Verifying Visual Gallery image references..."
    gallery_html_path = File.expand_path("doc/docs/visual/VisualGallery_md.html", __dir__)
    gallery_html = File.read(gallery_html_path, encoding: Encoding::UTF_8)
    gallery_refs = gallery_html.scan(%r{src="(images/[^"]+\.png)"}).flatten.uniq
    raise "No Visual Gallery image references found in #{gallery_html_path}" if gallery_refs.empty?

    gallery_refs.each do |rel_ref|
      full_ref = File.expand_path(File.join("doc/docs/visual", rel_ref), __dir__)
      raise "Broken Visual Gallery image reference: #{rel_ref}" unless File.exist?(full_ref) && File.size(full_ref).positive?
    end
    puts "  ✓ #{gallery_refs.size} Visual Gallery image references verified!"

    require_relative "test/visual/support/gallery_generator"
    full_page_examples = Xlsxrb::Visual::GalleryGenerator::FULL_PAGE_EXAMPLES
    png_dimensions = lambda do |path|
      header = File.binread(path, 24)
      raise "Invalid PNG header: #{path}" unless header&.start_with?("\x89PNG\r\n\x1A\n".b)

      header.unpack("x16N2")
    end

    trimmed_checked = 0
    gallery_refs.each do |rel_ref|
      match = rel_ref.match(%r{\Aimages/(.+)_page-(\d+)\.png\z})
      next unless match

      name, page_num = match.captures
      next if full_page_examples.include?(name)

      trimmed_path = File.expand_path(File.join("doc/docs/visual", rel_ref), __dir__)
      baseline_path = File.expand_path(File.join("test/visual/baselines", name, "page-#{page_num}.png"), __dir__)
      trimmed_w, trimmed_h = png_dimensions.call(trimmed_path)
      base_w, base_h = png_dimensions.call(baseline_path)
      if trimmed_w >= base_w && trimmed_h >= base_h
        raise "Visual Gallery image #{rel_ref} was not trimmed (#{trimmed_w}x#{trimmed_h} vs baseline #{base_w}x#{base_h}). " \
              "Ensure ImageMagick (magick/convert) is installed."
      end

      trimmed_checked += 1
    end
    raise "No trimmed Visual Gallery images verified" unless trimmed_checked.positive?

    puts "  ✓ #{trimmed_checked} trimmed Visual Gallery images verified smaller than baselines!"

    # Verify all Playground preset code examples execute without errors
    puts "Verifying Playground preset code examples..."
    require "json"
    require "tmpdir"
    preview_html_path = File.expand_path("doc/preview.html", __dir__)
    content = File.read(preview_html_path, encoding: Encoding::UTF_8)
    presets = content[%r{const PRESET_EXAMPLES = \{(.*?)\};\s*// Detect if running}m, 1]
    raise "No PRESET_EXAMPLES found in #{preview_html_path}" unless presets

    Dir.mktmpdir("xlsxrb_preset_verify") do |tmp_dir|
      presets.scan(/([a-z0-9_]+):\s*`([^`]+)`/m).each do |name, code|
        tmp_file = File.join(tmp_dir, "#{name}.xlsx")
        run_code = code.gsub(/Xlsxrb\.write\("[^"]+"\)/, "Xlsxrb.write(#{tmp_file.inspect})")
        # rubocop:disable Security/Eval
        eval(run_code, TOPLEVEL_BINDING)
        # rubocop:enable Security/Eval
        raise "Preset :#{name} failed to generate XLSX file in #{tmp_file}" unless File.exist?(tmp_file) && File.size(tmp_file) > 100

        puts "  ✓ preset :#{name} executed successfully (#{File.size(tmp_file)} bytes)"
      end
    end

    # Verify all examples in playground_examples.json (featured, read/load/transform, and all 90 visual examples)
    puts "Verifying Playground JSON catalog examples..."
    catalog_path = File.expand_path("doc/playground_examples.json", __dir__)
    catalog = JSON.parse(File.read(catalog_path, encoding: Encoding::UTF_8))
    all_catalog_items = (catalog["featured"] || []) + (catalog["categories"] || []).flat_map { |c| c["items"] || [] }
    raise "No catalog examples found in #{catalog_path}" if all_catalog_items.empty?

    all_catalog_items.each do |item|
      Dir.mktmpdir("xlsxrb_catalog_#{item["id"]}") do |item_dir|
        Dir.chdir(item_dir) do
          # rubocop:disable Security/Eval
          eval(item["code"], TOPLEVEL_BINDING)
          # rubocop:enable Security/Eval
          if item["mode"] == "write"
            written = Dir.glob("*.xlsx")
            raise "Catalog example #{item["id"]} failed to write an XLSX file" if written.empty? || File.size(written.first) <= 100
          end
        end
      end
    end
    puts "  ✓ #{all_catalog_items.size} Playground catalog examples verified!"
    puts "All Playground preset code examples verified!"
  end

  desc "Build and preview RDoc documentation locally"
  task preview: %i[doc check] do
    require "webrick"

    port = ENV.fetch("PORT", "8000").to_i

    # Configure WEBrick to serve 'doc' directory with Cross-Origin Isolation headers
    server = WEBrick::HTTPServer.new(
      Port: port,
      DocumentRoot: File.expand_path("doc", __dir__),
      Logger: WEBrick::Log.new(nil, WEBrick::BasicLog::WARN),
      AccessLog: [],
      RequestCallback: lambda { |_req, res|
        # Provide Cross-Origin Isolation headers for WebAssembly SharedArrayBuffer support
        res["Cross-Origin-Opener-Policy"] = "same-origin"
        res["Cross-Origin-Embedder-Policy"] = "require-corp"
        res["Cross-Origin-Resource-Policy"] = "cross-origin"
      }
    )

    puts "=================================================="
    puts " Starting local documentation server at:"
    puts " http://localhost:#{port}/"
    puts " Press Ctrl+C to stop the server"
    puts "=================================================="

    trap("INT") { server.shutdown }

    begin
      server.start
    rescue Errno::EADDRINUSE
      warn "\n[Error] Port #{port} is already in use by another process."
      warn "Please stop the other process or specify a different port."
      warn "Example: PORT=8080 bundle exec rake doc:preview\n\n"
      exit 1
    end
  end

  desc "Run doctests on Markdown and YARD Ruby examples"
  task :test do
    sh "bundle exec ruby -Ilib -Itest test/contract/doctest_test.rb"
  end

  desc "Run Playwright Chromium E2E smoke test against Live Playground and Visual Gallery"
  task :e2e do
    Rake::Task[:doc].invoke unless File.exist?(File.expand_path("doc/preview.html", __dir__))
    require "webrick"

    server = WEBrick::HTTPServer.new(
      BindAddress: "127.0.0.1",
      Port: 0,
      DocumentRoot: File.expand_path("doc", __dir__),
      Logger: WEBrick::Log.new(nil, WEBrick::BasicLog::WARN),
      AccessLog: [],
      RequestCallback: lambda { |_req, res|
        res["Cross-Origin-Opener-Policy"] = "same-origin"
        res["Cross-Origin-Embedder-Policy"] = "require-corp"
        res["Cross-Origin-Resource-Policy"] = "cross-origin"
      }
    )

    port = server.listeners.first.addr[1]
    thread = Thread.new { server.start }

    begin
      sh({ "PLAYGROUND_URL" => "http://127.0.0.1:#{port}" }, "node", File.expand_path("test/e2e/playwright_playground_smoke.mjs", __dir__))
    ensure
      server.shutdown
      thread.join(5)
    end
  end
end
desc "Generate RBS signature files from inline annotations"
task :sig do
  files = FileList["lib/**/*.rb"].to_a
  sh "bundle", "exec", "rbs-inline", "--output=sig/generated", "--base=lib", *files
end

desc "Run static type checking with Steep"
task typecheck: :sig do
  sh "bundle exec steep check"
end

namespace :mutant do
  desc "Run mutation testing on pure logic and algorithms (coordinates, serial, conversion); MUTANT_SHARD=2/5 runs one shard of it"
  task :pure do
    subject_groups = [
      {
        pattern: %r{\A(lib/xlsxrb/elements/coordinate_access\.rb|test/xlsxrb/elements_test\.rb)\z},
        tests: ["./test/xlsxrb/elements_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::Elements::CoordinateAccess#cells",
          "Xlsxrb::Elements::CoordinateAccess#[]"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/elements/cell\.rb|test/xlsxrb/elements_test\.rb)\z},
        tests: ["./test/xlsxrb/elements_test.rb"],
        shard: 1,
        subjects: [
          "Xlsxrb::Elements::Cell#ref",
          "Xlsxrb::Elements::Cell#to_i",
          "Xlsxrb::Elements::Cell#to_f",
          "Xlsxrb::Elements::Cell#to_s",
          "Xlsxrb::Elements::Cell#valid?",
          "Xlsxrb::Elements::Cell.calculate_column_letter",
          "Xlsxrb::Elements::Cell.calculate_column_index",
          "Xlsxrb::Elements::Cell.valid_coordinates?",
          "Xlsxrb::Elements::Cell.valid_value?",
          "Xlsxrb::Elements::Cell.validate",
          "Xlsxrb::Elements::Cell._parse_ref",
          "Xlsxrb::Elements::Cell._slice_row_cells"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/elements/worksheet\.rb|test/xlsxrb/elements_test\.rb)\z},
        tests: ["./test/xlsxrb/elements_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::Elements::Worksheet.valid_name?",
          "Xlsxrb::Elements::Worksheet#valid?"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/elements/column\.rb|test/xlsxrb/elements_test\.rb)\z},
        tests: ["./test/xlsxrb/elements_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::Elements::Column.valid_index?",
          "Xlsxrb::Elements::Column.validate",
          "Xlsxrb::Elements::Column#valid?"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/elements/row\.rb|test/xlsxrb/elements_test\.rb)\z},
        tests: ["./test/xlsxrb/elements_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::Elements::Row.valid_index?",
          "Xlsxrb::Elements::Row#valid?"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/elements/workbook\.rb|test/xlsxrb/elements_test\.rb)\z},
        tests: ["./test/xlsxrb/elements_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::Elements::Workbook#valid?"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/ooxml/utils\.rb|test/xlsxrb/ooxml/utils_test\.rb|test/xlsxrb/ooxml_test\.rb)\z},
        tests: ["./test/xlsxrb/ooxml/utils_test.rb", "./test/xlsxrb/ooxml_test.rb"],
        shard: 5,
        subjects: [
          "Xlsxrb::Ooxml::Utils.serial_to_date",
          "Xlsxrb::Ooxml::Utils.date_to_serial",
          "Xlsxrb::Ooxml::Utils.julian_day_to_serial",
          "Xlsxrb::Ooxml::Utils.julian_day",
          "Xlsxrb::Ooxml::Utils.datetime_to_serial",
          "Xlsxrb::Ooxml::Utils.serial_to_datetime",
          "Xlsxrb::Ooxml::Utils.utf16_length"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/ooxml/sheet_references\.rb|test/xlsxrb/ooxml/sheet_references_test\.rb)\z},
        tests: ["./test/xlsxrb/ooxml/sheet_references_test.rb"],
        shard: 5,
        subjects: [
          "Xlsxrb::Ooxml::SheetReferences.renamed",
          "Xlsxrb::Ooxml::SheetReferences.renamed_place",
          "Xlsxrb::Ooxml::SheetReferences.in_titles",
          "Xlsxrb::Ooxml::SheetReferences.plain?",
          "Xlsxrb::Ooxml::SheetReferences.series_name?"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/ooxml/zip_generator\.rb|test/zip_generator_test\.rb)\z},
        tests: ["./test/zip_generator_test.rb"],
        shard: 5,
        subjects: [
          "Xlsxrb::Ooxml::ZipGenerator.le16",
          "Xlsxrb::Ooxml::ZipGenerator.le32",
          "Xlsxrb::Ooxml::ZipGenerator.dos_datetime"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/stream_row\.rb|test/xlsxrb/stream_row_test\.rb)\z},
        tests: ["./test/xlsxrb/stream_row_test.rb"],
        shard: 5,
        subjects: [
          "Xlsxrb::StreamRow#valid?",
          "Xlsxrb::StreamRow#unmapped_data",
          "Xlsxrb::StreamRow#errors",
          "Xlsxrb::StreamRow#values"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/ooxml/cfb\.rb|test/xlsxrb/ooxml/cfb_test\.rb)\z},
        tests: ["./test/xlsxrb/ooxml/cfb_test.rb"],
        shard: 5,
        subjects: [
          "Xlsxrb::Ooxml::Cfb::Reader.cfb?",
          "Xlsxrb::Ooxml::Cfb::DirEntry#stream?",
          "Xlsxrb::Ooxml::Cfb::DirEntry#root?",
          "Xlsxrb::Ooxml::Cfb::DirEntry#storage?",
          "Xlsxrb::Ooxml::Cfb::Writer.write",
          "Xlsxrb::Ooxml::Cfb::Writer#initialize",
          "Xlsxrb::Ooxml::Cfb::Writer#split_into_sectors",
          "Xlsxrb::Ooxml::Cfb::Writer#serialize_dir_entry",
          "Xlsxrb::Ooxml::Cfb::Writer#insert_entry_to_tree",
          "Xlsxrb::Ooxml::Cfb::Writer#entry_name_before?"
        ]
      },
      {
        # Writer#build holds a fifth of all mutations, so it is a shard of its own.
        pattern: %r{\A(lib/xlsxrb/ooxml/cfb\.rb|test/xlsxrb/ooxml/cfb_test\.rb)\z},
        tests: ["./test/xlsxrb/ooxml/cfb_test.rb"],
        shard: 3,
        subjects: [
          "Xlsxrb::Ooxml::Cfb::Writer#build"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/ooxml/xml_builder\.rb|test/xlsxrb/ooxml_test\.rb)\z},
        tests: ["./test/xlsxrb/ooxml_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::Ooxml::XmlBuilder.escape",
          "Xlsxrb::Ooxml::XmlBuilder.encode_xstring",
          "Xlsxrb::Ooxml::XmlBuilder.unescape"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/dsl_helpers\.rb|test/xlsxrb/dsl_helpers_test\.rb)\z},
        tests: ["./test/xlsxrb/dsl_helpers_test.rb"],
        shard: 4,
        subjects: [
          "Xlsxrb::DslHelpers.normalize_column_indices",
          "Xlsxrb::DslHelpers.absolute_range",
          "Xlsxrb::DslHelpers.normalize_row_values",
          "Xlsxrb::DslHelpers.normalize_row_styles",
          "Xlsxrb::DslHelpers.check_column_style!",
          "Xlsxrb::DslHelpers.check_cell_text_length!",
          "Xlsxrb::DslHelpers.truncate_cell_text",
          "Xlsxrb::DslHelpers.validate_row_bounds!",
          "Xlsxrb::DslHelpers.compress_runs",
          "Xlsxrb::DslHelpers.complement_runs",
          "Xlsxrb::DslHelpers.area_ref",
          "Xlsxrb::DslHelpers.chunked_sqrefs",
          "Xlsxrb::DslHelpers.validate_runs!",
          "Xlsxrb::DslHelpers.date_style_variant",
          "Xlsxrb::DslHelpers.quote_sheet_name",
          "Xlsxrb::DslHelpers.format_absolute_reference",
          "Xlsxrb::DslHelpers.normalize_defined_name_value",
          "Xlsxrb::DslHelpers.sanitize_sheet_name"
        ]
      },
      {
        pattern: %r{\A(lib/xlsxrb/number_formatter\.rb|test/xlsxrb/number_formatter_test\.rb)\z},
        tests: ["./test/xlsxrb/number_formatter_test.rb"],
        shard: 2,
        subjects: [
          "Xlsxrb::NumberFormatter._format_type_for",
          "Xlsxrb::NumberFormatter.date_section?",
          "Xlsxrb::NumberFormatter.format_text",
          "Xlsxrb::NumberFormatter.format_number",
          "Xlsxrb::NumberFormatter.digits_text",
          "Xlsxrb::NumberFormatter.ratio_text",
          "Xlsxrb::NumberFormatter.serial_number",
          "Xlsxrb::NumberFormatter.format_date",
          "Xlsxrb::NumberFormatter.padded"
        ]
      }
    ]
    default_subjects = subject_groups.flat_map { |g| g[:subjects] }.uniq
    default_tests = subject_groups.flat_map { |g| g[:tests] }.uniq

    selected_groups = nil
    if ENV["MUTANT_SUBJECTS"]
      subjects = ENV["MUTANT_SUBJECTS"]
      subject_list = subjects.split(/\s+/)
      selected_groups = subject_groups.select { |g| g[:subjects].intersect?(subject_list) }
    elsif ENV["MUTANT_SHARD"]
      # CI runs the shards as parallel jobs. Each group names its shard, and the count given here must
      # be the number of shards the groups name, so a shard that no job runs fails every job.
      given = ENV.fetch("MUTANT_SHARD")
      shard, shard_count = given.match(%r{\A(\d+)/(\d+)\z})&.captures&.map(&:to_i)
      shards = subject_groups.map { |g| g.fetch(:shard) }.uniq.sort
      raise "MUTANT_SHARD=#{given} does not name one of the shards #{shards.join(", ")} of #{shards.size}, as in 1/#{shards.size}" unless shards == (1..shard_count.to_i).to_a && shards.include?(shard)

      selected_groups = subject_groups.select { |g| g[:shard] == shard }
      subjects = selected_groups.flat_map { |g| g[:subjects] }.join(" ")
      puts "Running shard #{shard}/#{shard_count} of the mutant run: #{selected_groups.sum { |g| g[:subjects].size }}/#{default_subjects.size} subjects"
    elsif ENV["MUTANT_FILES"]
      files = ENV["MUTANT_FILES"].split(/\s+/)
      unless files.intersect?(%w[Rakefile .mutant.yml])
        matched_groups = subject_groups.select do |g|
          files.any? { |file| g[:pattern].match?(file) }
        end
        if matched_groups.any?
          selected_groups = matched_groups
          matched_subjects = matched_groups.flat_map { |g| g[:subjects] }.uniq
          puts "Scoping mutant run to #{matched_subjects.size}/#{default_subjects.size} subjects based on changed files" if matched_subjects.size < default_subjects.size
          subjects = matched_subjects.join(" ")
        end
      end
    end

    subjects ||= default_subjects.join(" ")
    test_files = (selected_groups&.any? ? selected_groups.flat_map { |g| g[:tests] }.uniq : default_tests).select { |f| File.exist?(f) }
    requires = test_files.map { |f| "-r #{f}" }.join(" ")
    sh({ "RUBYOPT" => "#{ENV.fetch("RUBYOPT", "")} -W0".strip }, "bundle exec mutant run --usage opensource #{requires} -- #{subjects}")
  end

  desc "Mutate every method changed since MUTANT_BASE (default: origin/main or HEAD~1); advisory outside the subjects of mutant:pure"
  task :diff do
    base_ref = ENV.fetch("MUTANT_BASE", nil)
    if base_ref.nil? || base_ref.empty?
      base_ref = system("git rev-parse --verify origin/main > /dev/null 2>&1") ? "origin/main" : "HEAD~1"
    end
    namespace_exprs = ENV.fetch("MUTANT_NAMESPACE", "Xlsxrb*").split(/\s+/).reject(&:empty?)
    sh(
      { "RUBYOPT" => "#{ENV.fetch("RUBYOPT", "")} -W0".strip },
      "bundle", "exec", "mutant", "run",
      "--usage", "opensource",
      "--since", base_ref,
      "--", *namespace_exprs
    )
  end
end

namespace :coverage do
  desc "Enforce line and branch coverage thresholds on changed lines in lib/"
  task :diff do
    require_relative "test/support/diff_coverage"

    base_ref = ENV.fetch("DIFF_COVERAGE_BASE", nil)
    if base_ref.nil? || base_ref.empty?
      base_ref = system("git rev-parse --verify origin/main > /dev/null 2>&1") ? "origin/main" : "HEAD~1"
    end
    coverage_file = ENV.fetch("DIFF_COVERAGE_FILE", "coverage/coverage.json")
    min_line = Float(ENV.fetch("DIFF_COVERAGE_MIN_LINE", "90.0"))
    min_branch = Float(ENV.fetch("DIFF_COVERAGE_MIN_BRANCH", "80.0"))

    report = Xlsxrb::Quality::DiffCoverage.check(
      base_ref: base_ref,
      coverage_file: coverage_file,
      min_line: min_line,
      min_branch: min_branch
    )

    puts "Diff coverage vs #{report[:base_ref]}: lines=#{report[:line_percent]}% (#{report[:changed_lines_covered]}/#{report[:changed_lines_total]}, min #{report[:min_line]}%), branches=#{report[:branch_percent]}% (#{report[:changed_branches_covered]}/#{report[:changed_branches_total]}, min #{report[:min_branch]}%)"
    report[:files].each do |file_info|
      puts "  - #{file_info[:file]}: lines #{file_info[:lines_covered]}/#{file_info[:lines_total]}, branches #{file_info[:branches_covered]}/#{file_info[:branches_total]}"
    end

    abort("Diff coverage gate failed against #{report[:base_ref]}") unless report[:passed]
  end
end

namespace :audit do
  desc "Audit unmapped_data, extension URIs, and unknown OOXML parts across an XLSX corpus"
  task :unmapped do
    $LOAD_PATH.unshift(File.expand_path("lib", __dir__))
    require_relative "test/support/unmapped_audit"

    corpus_dirs = ENV.fetch("CORPUS_DIRS", "test/fixtures").split(/[,:]/).reject(&:empty?)
    report = Xlsxrb::Audit::UnmappedAudit.scan(corpus_dirs)
    if ENV["FORMAT"] == "json"
      puts Xlsxrb::Audit::UnmappedAudit.format_json(report)
    else
      puts Xlsxrb::Audit::UnmappedAudit.format_markdown(report)
    end
  end

  desc "Audit ECMA-376 XSD elements and attributes against Reader/Writer support"
  task :xsd_coverage do
    $LOAD_PATH.unshift(File.expand_path("lib", __dir__))
    require_relative "test/support/xsd_spec_coverage"

    all_types = ENV["ALL_TYPES"] == "1"
    report = Xlsxrb::Audit::XsdSpecCoverage.analyze(all_types: all_types)
    if ENV["FORMAT"] == "json"
      puts Xlsxrb::Audit::XsdSpecCoverage.format_json(report)
    else
      puts Xlsxrb::Audit::XsdSpecCoverage.format_markdown(report)
    end
  end
end

namespace :fuzz do
  desc "Run structured OOXML mutation fuzzer with shrinking"
  task :ooxml do
    $LOAD_PATH.unshift(File.expand_path("lib", __dir__))
    require_relative "test/support/structured_ooxml_fuzzer"

    iterations = Integer(ENV.fetch("FUZZ_ITERATIONS", "500"))
    raw_seed = ENV.fetch("FUZZ_SEED", "").strip
    seed = raw_seed.empty? ? Random.new_seed : Integer(raw_seed)
    timeout_seconds = Float(ENV.fetch("FUZZ_TIMEOUT", "2.0"))
    output_dir = ENV.fetch("FUZZ_OUTPUT_DIR", "tmp/fuzz_failures")

    fuzzer = Xlsxrb::Fuzz::StructuredOoxmlFuzzer.new(timeout_seconds: timeout_seconds)
    result = fuzzer.run(iterations: iterations, seed: seed, output_dir: output_dir)

    puts "Fuzzed #{result[:iterations]} OOXML inputs (seed=#{result[:seed]}): #{result[:passed]} parsed, #{result[:allowed_errors]} allowed errors, #{result[:failures].size} unexpected failures"
    next if result[:failures].empty?

    result[:failures].each do |failure|
      warn "FAILURE iter=#{failure[:iteration]} seed_name=#{failure[:seed_name]} mode=#{failure[:mode]} #{failure[:exception_class]}: #{failure[:message]} (#{failure[:original_bytesize]} -> #{failure[:minimized_bytesize]} bytes)"
    end
    abort("Structured OOXML fuzzer detected #{result[:failures].size} unexpected failure(s); reproducers saved under #{output_dir}")
  end
end

namespace :api do
  desc "Regenerate @api public interface snapshot from sig/generated/*.rbs and the loaded library"
  task :snapshot do
    $LOAD_PATH.unshift(File.expand_path("lib", __dir__))
    require "xlsxrb"
    require_relative "test/support/public_api_snapshot"

    snapshot = Xlsxrb::Quality::PublicApiSnapshot.extract(sig_dir: File.expand_path("sig/generated", __dir__))
    path = File.expand_path("test/fixtures/public_api_snapshot.json", __dir__)
    File.write(path, Xlsxrb::Quality::PublicApiSnapshot.format_json(snapshot))
    puts "Wrote #{path} (#{snapshot.map { |section, entries| "#{entries.size} #{section}" }.join(", ")})"
  end
end

namespace :perf do
  desc "Measure deterministic 10,000-row allocation baseline and write test/performance/baseline.json"
  task :baseline do
    $LOAD_PATH.unshift(File.expand_path("lib", __dir__))
    $LOAD_PATH.unshift(File.expand_path("test", __dir__))
    require "json"
    require "tempfile"
    require "test_helper"
    require_relative "test/performance/throughput_test"
    Test::Unit::AutoRunner.need_auto_run = false if defined?(Test::Unit::AutoRunner)

    rows = 10_000
    write_allocated = nil
    read_allocated = nil

    Tempfile.create(["perf_baseline", ".xlsx"]) do |file|
      GC.start
      GC.disable
      alloc_before_write = GC.stat(:total_allocated_objects)

      Xlsxrb.write(file.path) do |wb|
        wb.sheet("Data") do |sheet|
          rows.times do |i|
            sheet.row(["Row #{i}", i, "Status #{i}", 42.5])
          end
        end
      end

      alloc_after_write = GC.stat(:total_allocated_objects)
      GC.enable
      write_allocated = alloc_after_write - alloc_before_write

      GC.start
      GC.disable
      alloc_before_read = GC.stat(:total_allocated_objects)
      row_count = 0

      Xlsxrb.read(file.path) do |sheet|
        sheet.each { |_row| row_count += 1 }
      end

      alloc_after_read = GC.stat(:total_allocated_objects)
      GC.enable
      raise "Expected #{rows} rows, got #{row_count}" unless row_count == rows

      read_allocated = alloc_after_read - alloc_before_read
    end

    source = nil
    allocated = lambda do |&work|
      2.times { work.call }
      GC.start
      before = GC.stat(:total_allocated_objects)
      work.call
      GC.stat(:total_allocated_objects) - before
    end
    chart_write_allocated = allocated.call { source = ThroughputTest.chart_workbook }
    chart_read_allocated = allocated.call { ThroughputTest.load_charts(source) }

    baseline = {
      rows: rows,
      write_alloc_total: write_allocated,
      write_alloc_per_row: (write_allocated.to_f / rows).round(2),
      read_alloc_total: read_allocated,
      read_alloc_per_row: (read_allocated.to_f / rows).round(2),
      chart_write_alloc_total: chart_write_allocated,
      chart_read_alloc_total: chart_read_allocated,
      max_regression_ratio: 1.20,
      ruby_version: RUBY_VERSION
    }
    baseline_path = File.expand_path("test/performance/baseline.json", __dir__)
    File.write(baseline_path, "#{JSON.pretty_generate(baseline)}\n")
    puts "Wrote #{baseline_path}: write=#{write_allocated} (#{baseline[:write_alloc_per_row]}/row), read=#{read_allocated} (#{baseline[:read_alloc_per_row]}/row), 40 charts write=#{chart_write_allocated} read=#{chart_read_allocated}"
  end
end
