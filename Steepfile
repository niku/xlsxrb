# frozen_string_literal: true

target :lib do
  signature "sig"
  check "lib"

  library "date"
  library "time"
  library "securerandom"
  library "openssl"
  library "pathname"
  library "tempfile"
  library "uri"
  library "bigdecimal"
  library "fileutils"
  library "stringio"
  library "zlib"

  repo_path "sig"

  configure_code_diagnostics(Steep::Diagnostic::Ruby.lenient) do |hash|
    # RBS 4.3+ marks DateTime as deprecated, but xlsxrb must still distinguish
    # caller-supplied DateTime values from Date (DateTime < Date).
    hash[Steep::Diagnostic::Ruby::DeprecatedReference] = :information
  end
end
