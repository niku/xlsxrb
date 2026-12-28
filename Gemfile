# frozen_string_literal: true

source "https://rubygems.org"

# Runtime dependencies must be specified in xlsxrb.gemspec.
# End-user production environments only resolve gemspec dependencies; this Gemfile
# is strictly for development/testing and is never packaged or loaded by consumers.
gemspec

# Development and test dependencies are listed flatly in alphabetical order:
# - No `group`: Gemfile is dev-only; grouping does not affect consumers or CI.
# - No `require: false`: Bundler.require is not used; files are required explicitly.
# - No version constraints: Gemfile.lock is gitignored; CI resolves latest compatible versions.
gem "benchmark-ips"
gem "bundler-audit"
gem "irb"
gem "memory_profiler"
gem "mutant"
gem "mutant-test-unit"
gem "nokogiri"
gem "pbt", ">= 1.1"
gem "rake"
gem "rbs-inline"
gem "rubocop"
gem "rubocop-rake"
gem "ruby-lsp"
# ruby_wasm 2.11.1 has no built gem for Ruby 4.1, and building it takes Rust 1.89 or later.
# Only `rake wasm` and the documentation tasks that run it use this gem; run them on Ruby 4.0.
gem "ruby_wasm" if RUBY_VERSION < "4.1"
gem "rubyzip"
gem "simplecov"
gem "simplecov_json_formatter"
gem "steep"
gem "test-unit"
gem "webrick"
