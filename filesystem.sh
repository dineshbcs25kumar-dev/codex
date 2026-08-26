#!/bin/bash
# filesystem_test.sh - Basic file system check

echo "=== File System Check ==="

# Show mounted file systems
df -h

# Show inode usage
df -i

# List active mounts
mount | grep "^/"

# Check for orphaned locks
ls -l /tmp | grep lock

echo "=== End of File System Report ==="
