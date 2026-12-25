# -*- coding: utf-8 -*-
"""试验：用 ctypes 调 GetAdaptersAddresses 取 IP/掩码，不启动子进程。"""
import ctypes
import socket
import sys
import time
from ctypes import wintypes

AF_INET = 2
GAA_FLAG_SKIP_ANYCAST = 0x0002
GAA_FLAG_SKIP_MULTICAST = 0x0004
GAA_FLAG_SKIP_DNS_SERVER = 0x0008
ERROR_BUFFER_OVERFLOW = 111
MAX_ADAPTER_ADDRESS_LENGTH = 8


class SOCKET_ADDRESS(ctypes.Structure):
    _fields_ = [("lpSockaddr", ctypes.POINTER(ctypes.c_byte)),
                ("iSockaddrLength", ctypes.c_int)]


class IP_ADAPTER_UNICAST_ADDRESS(ctypes.Structure):
    pass


IP_ADAPTER_UNICAST_ADDRESS._fields_ = [
    ("Length", wintypes.ULONG),
    ("Flags", wintypes.DWORD),
    ("Next", ctypes.POINTER(IP_ADAPTER_UNICAST_ADDRESS)),
    ("Address", SOCKET_ADDRESS),
    ("PrefixOrigin", ctypes.c_int),
    ("SuffixOrigin", ctypes.c_int),
    ("DadState", ctypes.c_int),
    ("ValidLifetime", wintypes.ULONG),
    ("PreferredLifetime", wintypes.ULONG),
    ("LeaseLifetime", wintypes.ULONG),
    ("OnLinkPrefixLength", ctypes.c_ubyte),
]


class IP_ADAPTER_ADDRESSES(ctypes.Structure):
    pass


IP_ADAPTER_ADDRESSES._fields_ = [
    ("Length", wintypes.ULONG),
    ("IfIndex", wintypes.DWORD),
    ("Next", ctypes.POINTER(IP_ADAPTER_ADDRESSES)),
    ("AdapterName", ctypes.c_char_p),
    ("FirstUnicastAddress", ctypes.POINTER(IP_ADAPTER_UNICAST_ADDRESS)),
    ("FirstAnycastAddress", ctypes.c_void_p),
    ("FirstMulticastAddress", ctypes.c_void_p),
    ("FirstDnsServerAddress", ctypes.c_void_p),
    ("DnsSuffix", ctypes.c_wchar_p),
    ("Description", ctypes.c_wchar_p),
    ("FriendlyName", ctypes.c_wchar_p),
    ("PhysicalAddress", ctypes.c_ubyte * MAX_ADAPTER_ADDRESS_LENGTH),
    ("PhysicalAddressLength", wintypes.DWORD),
    ("Flags", wintypes.DWORD),
    ("Mtu", wintypes.DWORD),
    ("IfType", wintypes.DWORD),
    ("OperStatus", ctypes.c_int),
    ("Ipv6IfIndex", wintypes.DWORD),
    ("ZoneIndices", wintypes.DWORD * 16),
    ("FirstPrefix", ctypes.c_void_p),
]


def win_pairs():
    buf = ctypes.create_string_buffer(32 * 1024)
    size = wintypes.ULONG(len(buf))
    flags = GAA_FLAG_SKIP_ANYCAST | GAA_FLAG_SKIP_MULTICAST | GAA_FLAG_SKIP_DNS_SERVER
    fn = ctypes.windll.iphlpapi.GetAdaptersAddresses
    fn.argtypes = [wintypes.ULONG, wintypes.ULONG, ctypes.c_void_p,
                   ctypes.POINTER(IP_ADAPTER_ADDRESSES), ctypes.POINTER(wintypes.ULONG)]
    fn.restype = wintypes.ULONG
    r = fn(AF_INET, flags, None, ctypes.cast(buf, ctypes.POINTER(IP_ADAPTER_ADDRESSES)), ctypes.byref(size))
    if r == ERROR_BUFFER_OVERFLOW:
        buf = ctypes.create_string_buffer(size.value)
        r = fn(AF_INET, flags, None, ctypes.cast(buf, ctypes.POINTER(IP_ADAPTER_ADDRESSES)), ctypes.byref(size))
    if r != 0:
        raise OSError(f"GetAdaptersAddresses={r}")
    out = []
    p = ctypes.cast(buf, ctypes.POINTER(IP_ADAPTER_ADDRESSES))
    while p:
        a = p.contents
        u = a.FirstUnicastAddress
        while u:
            ua = u.contents
            sa = ua.Address
            if sa.lpSockaddr and sa.iSockaddrLength >= 8:
                raw = ctypes.string_at(sa.lpSockaddr, sa.iSockaddrLength)
                ip = socket.inet_ntoa(raw[4:8])
                plen = ua.OnLinkPrefixLength
                mask = ".".join(str((0xFFFFFFFF << (32 - plen) >> s) & 0xFF) for s in (24, 16, 8, 0)) if plen else "0.0.0.0"
                out.append((ip, mask, a.FriendlyName or ""))
            u = ua.Next
        p = a.Next
    return out


t0 = time.time()
for _ in range(3):
    pairs = win_pairs()
    print(round(time.time() - t0, 3), pairs)
    t0 = time.time()
