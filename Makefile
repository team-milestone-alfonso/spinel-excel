SPINEL ?= spinel
PYTHON ?= python3

.PHONY: test
test:
	"$(PYTHON)" test/fixtures.py test "$(SPINEL)"
