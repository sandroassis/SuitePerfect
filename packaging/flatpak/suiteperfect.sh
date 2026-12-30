#!/bin/sh
export ELECTRON_OZONE_PLATFORM_HINT="${ELECTRON_OZONE_PLATFORM_HINT:-auto}"
exec /app/bin/zypak-wrapper.sh /app/suiteperfect/suiteperfect "$@"
