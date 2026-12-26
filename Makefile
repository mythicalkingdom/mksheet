# mksheet - the spreadsheet layer of the MK programs (Free Pascal, no GUI, no terminal)
#   make test    build and run the unit tests (tests/*_test.pas) and the corpus test
#   make clean
# mkdb (the database connections) is a git submodule (MKDB=../mkdb for a sibling checkout).
# The corpus test reads real .WK1 / .WKS files from private-samples/ or from the folder SAMPLES= (it is skipped when there is none).
FPC   = fpc
MKDB ?= mkdb
FLAGS = -Mobjfpc -Sh -O2 -Fusrc -Fu$(MKDB)/src -FEbuild -FUbuild
SRCS  = $(wildcard src/*.pas) $(wildcard src/*.inc) $(wildcard $(MKDB)/src/*.pas)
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

# timings at large sizes (not a test): make bench N=1000000
N ?= 200000
bench: build/bench
	./build/bench $(N)

build/bench: tests/bench.pas $(SRCS)
	$(FPC) $(FLAGS) $<

.PHONY: bench

# the helper program: JSON requests, one per line (see src/uHelper.pas)
build/mksheet-helper: tools/mksheet_helper.pas $(SRCS)
	$(FPC) $(FLAGS) -o$@ $<

helper: build/mksheet-helper

.PHONY: helper
