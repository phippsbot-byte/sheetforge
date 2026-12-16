class Sheetforge < Formula
  desc "Lossless, zero-LibreOffice spreadsheet engine, CLI, and MCP server for AI agents"
  homepage "https://github.com/phippsbot-byte/sheetforge"
  version "0.10.0"
  license any_of: ["MIT", "Apache-2.0"]

  on_macos do
    on_arm do
      url "https://github.com/phippsbot-byte/sheetforge/releases/download/v#{version}/sheetforge-v#{version}-aarch64-apple-darwin.tar.gz"
    end
  end

  on_linux do
    on_intel do
      url "https://github.com/phippsbot-byte/sheetforge/releases/download/v#{version}/sheetforge-v#{version}-x86_64-unknown-linux-gnu.tar.gz"
    end
  end

  def install
    bin.install "sheetforge"
  end

  test do
    assert_match "sheetforge", shell_output("#{bin}/sheetforge --version")
  end
end
