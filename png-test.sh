#!/bin/bash
# infra_test.sh - Basic system health check

echo "=== CPU Load ==="
uptime

echo "=== Memory Usage ==="
free -h

echo "=== Disk Usage ==="
df -h

echo "=== Top 5 Processes by CPU ==="
ps -eo pid,comm,%cpu,%mem --sort=-%cpu | head -n 6

echo "=== Network Connectivity ==="
ping -c 3 google.com

echo "=== Open Ports ==="
netstat -tuln | head -n 10
