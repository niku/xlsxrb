# Fuzz & PBT Regression Fixtures

Drop any minimized `.xlsx` reproducer (for example, `failure_<seed>_<iter>.xlsx` downloaded from the scheduled OOXML fuzzing workflow) into this directory with an optional matching `.json` sidecar file:

```json
{
  "description": "Short summary of the bug",
  "password": null
}
```

Every `.xlsx` file in `test/fixtures/regressions/` is automatically discovered and verified by `test/xlsxrb/fuzz_regressions_test.rb` during `bundle exec rake test`, ensuring both `Xlsxrb.load` and `Xlsxrb.read` either parse cleanly or raise an allowed domain exception without hanging or raising unexpected crashes.
