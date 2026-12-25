.PHONY: build test lint fmt check msrv run clean

# Minimum supported Rust version, read from Cargo.toml.
MSRV := $(shell sed -n 's/^rust-version = "\(.*\)"/\1/p' Cargo.toml)

build:
	cargo build --locked

test:
	cargo test --locked --all-targets

lint:
	cargo fmt -- --check
	cargo clippy --locked --all-targets -- -D warnings

fmt:
	cargo fmt

check: lint test

msrv:
	cargo +$(MSRV) check --locked --all-targets

.PHONY: prepare-dependency-ci test-linux
APT_GET ?= sudo apt-get

prepare-dependency-ci:
	$(APT_GET) update
	$(APT_GET) install -y gnome-keyring dbus-x11

test-linux:
	dbus-run-session -- bash -euo pipefail -c 'printf "\n" | gnome-keyring-daemon --unlock --components=secrets; exec $(MAKE) test'


run:
	cargo run --locked --

clean:
	cargo clean
