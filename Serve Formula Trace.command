#!/bin/bash
# Use the manifest already installed by Finder. No access to Excel's container.
exec /bin/bash "$(dirname "$0")/Start Formula Trace.command" --serve-only
