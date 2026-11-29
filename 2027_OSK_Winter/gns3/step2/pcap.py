"""Identify distinct UDP flow tuples in a classic Ethernet PCAP."""

import ipaddress
import struct


def udp_flows(path, source, destination, port):
    source = ipaddress.IPv4Address(source).packed
    destination = ipaddress.IPv4Address(destination).packed
    flows = {}
    with path.open("rb") as capture:
        header = capture.read(24)
        endian = {
            b"\xd4\xc3\xb2\xa1": "<", b"\xa1\xb2\xc3\xd4": ">",
            b"\x4d\x3c\xb2\xa1": "<", b"\xa1\xb2\x3c\x4d": ">",
        }.get(header[:4])
        if endian is None or struct.unpack_from(endian + "I", header, 20)[0] & 0xffff != 1:
            raise ValueError(f"Expected classic Ethernet PCAP: {path}")
        while packet_header := capture.read(16):
            _, _, included, _ = struct.unpack(endian + "IIII", packet_header)
            frame = capture.read(included)
            if len(frame) != included:
                raise ValueError(f"Truncated packet in {path}")
            if len(frame) < 42 or frame[12:14] != b"\x08\x00":
                continue
            ip = frame[14:]
            udp_offset = (ip[0] & 0x0f) * 4
            if len(ip) < udp_offset + 8 or ip[9] != 17:
                continue
            if ip[12:16] != source or ip[16:20] != destination:
                continue
            if struct.unpack_from("!H", ip, 6)[0] & 0x1fff:
                continue
            source_port, target_port = struct.unpack_from("!HH", ip, udp_offset)
            if target_port == port:
                flows[source_port] = flows.get(source_port, 0) + 1
    return flows
