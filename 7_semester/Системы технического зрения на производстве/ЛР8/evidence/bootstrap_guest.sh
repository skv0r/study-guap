#!/bin/sh
set -eu
cd "$HOME/LR8_VM"
{
    uname -a
    cat /etc/os-release
    lscpu
    free -h
    python3 -c 'import platform, cv2, numpy; print("Python",platform.python_version(),"OpenCV",cv2.__version__,"NumPy",numpy.__version__)'
} > system.txt
(cd data && sha256sum -c common_test.sha256) > checksum.txt
[ "$(uname -m)" = x86_64 ]
[ "$(nproc)" -eq 2 ]
{
    printf 'Virtual machine: STZ8-Debian, local installation\n'
    printf 'Installation date: %s\n' "$(date -I)"
    printf 'Official Debian system image: debian-13-generic-amd64.tar.xz, SHA-512:\n'
    cat iso-checksum.txt
    grep '^PRETTY_NAME=' /etc/os-release
    printf 'Architecture: %s\n' "$(uname -m)"
    printf 'VirtualBox: 7.2.22r175245\n'
    python3 -c 'import platform, cv2, numpy; print("Python",platform.python_version(),"OpenCV",cv2.__version__,"NumPy",numpy.__version__)'
    printf 'VM: 2 vCPU, 4096 MiB RAM, 30 GiB dynamically allocated VDI, NAT\n'
    printf 'Lab directory: %s\n' "$HOME/LR8_VM"
    printf 'Source video SHA256:\n'
    cat data/common_test.sha256
    cat checksum.txt
} > vm_manifest.txt
mkdir -p runs
ls -ld program data
cat checksum.txt
tail -n 1 system.txt
