# frozen_string_literal: true

require "xlsx"
require "xlsx/cli"

exit Xlsx::CLI.run(ARGV)
