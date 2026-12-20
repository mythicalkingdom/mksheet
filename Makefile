# mksheet - the spreadsheet layer of the MK programs (Free Pascal, no GUI, no terminal)
#   make test    build and run the unit tests (tests/*_test.pas) and the corpus test
#   make clean
# The corpus test reads real .WK1 / .WKS files from private-samples/ or from the folder SAMPLES= (it is skipped when there is none).
FPC   = fpc
FLAGS = -Mobjfpc -Sh -O2 -Fusrc -FEbuild -FUbuild
SRCS  = $(wildcard src/*.pas)
TESTS = $(filter-out build/corpus_test,$(patsubst tests/%.pas,build/%,$(wildcard tests/*_test.pas)))

all: test

build/%_test: tests/%_test.pas $(SRCS)
	$(FPC) $(FLAGS) $<

test: $(TESTS) build/corpus_test
	@for t in $(TESTS); do ./$$t || exit 1; done
	MKSHEET_SAMPLES="$(SAMPLES)" ./build/corpus_test

build/corpus_test: tests/corpus_test.pas $(SRCS)
	$(FPC) $(FLAGS) $<

clean:
	rm -rf build/*

.PHONY: all test clean
