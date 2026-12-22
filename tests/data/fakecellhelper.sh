#!/bin/sh
# A stand-in helper for tests/cellhelper_test.pas, with fixed answers.
case "$1" in
describe)
  echo '{"protocol":1,"name":"Fake Cells","actions":[{"id":"one","label":"One Value"},{"id":"block","label":"A Block"},
   {"id":"column","label":"A Column"},{"id":"paras","label":"Paragraphs"}]}'
  ;;
run)
  cat >/dev/null
  case "$2" in
  one) echo '{"ok":true,"value":42}' ;;
  block) echo '{"ok":true,"notice":"from the fake","values":[["Item","Price","Twice"],["apple",2.5,"=C6*2"],["007",true]]}' ;;
  column) echo '{"ok":true,"values":[1,2,3]}' ;;
  paras) echo '{"ok":true,"paragraphs":[{"runs":[{"text":"In the "},{"text":"beginning","italic":true}]},{"text":"second ä"}]}' ;;
  fail) echo "module not found" >&2; exit 3 ;;
  cancel) echo '{"ok":false,"cancelled":true}' ;;
  esac
  ;;
esac
