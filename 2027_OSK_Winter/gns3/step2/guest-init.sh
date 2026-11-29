#!/bin/busybox sh
set -eu
/bin/busybox --install -s /bin
export PATH=/usr/bin:/usr/sbin:/sbin:/bin
mount -t proc proc /proc
mount -t sysfs sysfs /sys
mount -t devtmpfs devtmpfs /dev
exec </dev/ttyS0 >/dev/ttyS0 2>&1
mkdir -p /dev/pts
ln -s /run /var/run
mount -t tmpfs tmpfs /run
mkdir -p /run/frr /var/log/frr /var/tmp/frr /var/lib/frr
mount -t devpts devpts /dev/pts
for arg in $(cat /proc/cmdline); do
    case "$arg" in mpo_node=*) node=${arg#*=} ;; esac
done
hostname "$node"
insmod /boot/e1000.ko
/sbin/ip link set lo up
case "$node" in
    Spine-*|Leaf-*)
        for path in /sys/class/net/eth*; do /sbin/ip link set "${path##*/}" up; done
        sysctl -w net.ipv4.ip_forward=1 net.ipv4.fib_multipath_hash_policy=1
        cp "/lab/$node.conf" /etc/frr/frr.conf
        chown frr:frr /etc/frr/frr.conf /run/frr /var/log/frr /var/tmp/frr /var/lib/frr
        /usr/lib/frr/mgmtd -d
        /usr/lib/frr/zebra -d -A 127.0.0.1
        /usr/lib/frr/bgpd -d -A 127.0.0.1
        vtysh -b
        ;;
    Host-*)
        index=${node##*-}
        /sbin/ip link set eth0 up
        /sbin/ip addr add "192.168.$index.10/24" dev eth0
        /sbin/ip route add default via "192.168.$index.1"
        ;;
    *) exit 1 ;;
esac
stty -echo </dev/ttyS0
echo MPO_READY
export PS1='mpo# '
exec setsid cttyhack /bin/sh -i </dev/ttyS0 >/dev/ttyS0 2>&1
