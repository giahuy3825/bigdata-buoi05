#!/usr/bin/env bash
set -e
/usr/sbin/sshd
exec tail -f /dev/null
