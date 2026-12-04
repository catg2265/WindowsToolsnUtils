#!/usr/bin/env bash

set -e

echo "==> Installing Homebrew (if needed)..."

if ! command -v brew >/dev/null 2>&1; then
  NONINTERACTIVE=1 /bin/bash -c \
    "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
fi

# Load brew into PATH (Apple Silicon + Intel)
if [[ -d "/opt/homebrew" ]]; then
  eval "$(/opt/homebrew/bin/brew shellenv)"
else
  eval "$(/usr/local/bin/brew shellenv)"
fi

echo "==> Updating Homebrew..."
brew update

echo "==> Installing runtimes..."

# Java (equivalent to Oracle JRE / OpenJDK 17)
brew install openjdk@17

# .NET runtime (latest LTS-ish replacement for 7)
brew install --cask dotnet

echo "==> Installing applications..."

# Browser
brew install --cask google-chrome

# Media player
brew install --cask vlc

# Office suite
brew install --cask libreoffice

brew install duti

# Wait a moment to ensure apps are registered
sleep 5

# Set defaults
duti -s com.google.Chrome http
duti -s com.google.Chrome https
duti -s com.google.Chrome .html all

duti -s org.videolan.vlc .mp4 all
duti -s org.videolan.vlc .mkv all
duti -s org.videolan.vlc .avi all

duti -s org.libreoffice.script .doc all
duti -s org.libreoffice.script .docx all
duti -s org.libreoffice.script .odt all

echo "==> Cleaning up..."
brew uninstall duti
brew cleanup

echo "==> Done!"