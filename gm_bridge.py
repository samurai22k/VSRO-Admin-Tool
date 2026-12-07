"""Live Silkroad Gateway -> Agent GM Bridge for instant in-game commands.

Connects to the Silkroad server as a clientless GM character (default account
``gmbridge``, character ``GMBridge``) so that teleporting an online character in
the Admin Tool executes real GM commands (``/WP`` + ``/RECALLUSER``) and takes
effect immediately in-game without kicking the admin's active game client.
"""

from __future__ import annotations

from dataclasses import dataclass
import random
import socket
import struct
import threading
import time
from typing import Any, Callable

from Crypto.Cipher import Blowfish


# Silkroad Gateway/Agent protocol opcodes (vSRO 1.188)
OP_HANDSHAKE = 0x5000
OP_HANDSHAKE_ACCEPT = 0x9000
OP_IDENTITY = 0x2001
OP_MASSIVE = 0x600D
OP_PING = 0x2002

OP_PATCH_REQ = 0x6100
OP_PATCH_RES = 0xA100
OP_SHARD_LIST_REQ = 0x6101
OP_SHARD_LIST_RES = 0xA101
OP_LOGIN_REQ = 0x6102
OP_LOGIN_RES = 0xA102
OP_CAPTCHA_SUBMIT = 0x6323
OP_CAPTCHA_PROMPT = 0x2322

OP_AGENT_AUTH_REQ = 0x6103
OP_AGENT_AUTH_RES = 0xA103
OP_CHAR_ACTION_REQ = 0x7007
OP_CHAR_ACTION_RES = 0xB007
OP_CHAR_SELECT_REQ = 0x7001
OP_CHAR_SELECT_RES = 0xB001
OP_CHAR_DATA_START = 0x34A5
OP_CHAR_DATA_CHUNK = 0x3013
OP_CHAR_DATA_END = 0x34A6
OP_CHAR_CELESTIAL = 0x3020
OP_SPAWN_CONFIRM = 0x3012
OP_WARP_START = 0x34B5
OP_WARP_ACCEPT = 0x34B6
OP_GM_CMD_REQ = 0x7010
OP_GM_CMD_RES = 0xB010
OP_CHAT_REQ = 0x7025
OP_CHAT_RES = 0xB025
OP_CHAT_RECV = 0x3026
OP_NOTICE = 0x300C
OP_AGENT_DISCONNECT = 0x300A

# 0x7010 GM Operator Sub-Commands (verified from SR_GameServer.exe switch table 0x51df78)
GM_CMD_FIND_USER = 0x0001
GM_CMD_GO_TOWN = 0x0002
GM_CMD_TO_TOWN = 0x0003
GM_CMD_STAT = 0x0005
GM_CMD_MAKE_ITEM = 0x0007
GM_CMD_MOVE_TO_USER = 0x0008
GM_CMD_SET_TIME = 0x000A
GM_CMD_LOAD_MONSTER = 0x000C
GM_CMD_BAN = 0x000D
GM_CMD_INVISIBLE = 0x000E
GM_CMD_INVINCIBLE = 0x000F
GM_CMD_WP = 0x0010
GM_CMD_RECALL_USER = 0x0011
GM_CMD_RECALL_GUILD = 0x0012
GM_CMD_EVENT_ON = 0x0015
GM_CMD_EVENT_OFF = 0x0016
GM_CMD_SIEGE = 0x0021

# 0x7025 / 0x3026 Chat & Notice Types
CHAT_ALL = 0x01
CHAT_WHISPER = 0x02
CHAT_GM_PINK = 0x03
CHAT_PARTY = 0x04
CHAT_GUILD = 0x05
CHAT_GLOBAL = 0x06
CHAT_NOTICE = 0x07
CHAT_UNION = 0x0B

CHAT_TYPE_LABELS: dict[int, str] = {
    CHAT_ALL: "All",
    CHAT_WHISPER: "Whisper",
    CHAT_GM_PINK: "GM",
    CHAT_PARTY: "Party",
    CHAT_GUILD: "Guild",
    CHAT_GLOBAL: "Global",
    CHAT_NOTICE: "Notice",
    CHAT_UNION: "Union",
}

SIEGE_ACTION_CODES: dict[str, int] = {
    "STARTWAR": 1,
    "ENDWAR": 2,
    "STARTTAX": 3,
    "ENDTAX": 4,
    "STARTREQ": 5,
    "ENDREQ": 6,
}


_CRC_POLYS: tuple[int, ...] = (
    0x968BD6B1, 0x77073096, 0xEE0E612C, 0x990951BA, 0x076DC419, 0x706AF48F, 0xE963A535, 0x9E6495A3,
    0x0EDB8832, 0x79DCB8A4, 0xE0D5E91E, 0x97D2D988, 0x09B64C2B, 0x7EB17CBD, 0xE7B82D07, 0x90BF1D91,
    0x1DB71064, 0x6AB020F2, 0xF3B17148, 0x8CBE41DE, 0x1ADAD47D, 0x6DDDE4EB, 0xF4D4B551, 0x83D385C7,
    0x136C9856, 0x646BA8C0, 0xFD62F97A, 0x8A65C9EC, 0x14015C4F, 0x63066CD9, 0xFA0F3D63, 0x8D080DF5,
    0x3B6E20C8, 0x4C69105E, 0xD56041E4, 0xA2677172, 0x3C03E4D1, 0x4B04D447, 0xD20D85FD, 0xA50AB56B,
    0x35B5A8FA, 0x42B2986C, 0xDBBBC9D6, 0xACBCF940, 0x32D86CE3, 0x45DF5C75, 0xDCD60DCF, 0xABD13D59,
    0x26D930AC, 0x51DE003A, 0xC8D75180, 0xBFD06116, 0x21B4F4B5, 0x56B3C423, 0xCFBA9599, 0xB8B7A50F,
    0x2802B89E, 0x5F058808, 0xC6ECD9B2, 0xB10BE924, 0x2F6F7C87, 0x58684C11, 0xC1611DAB, 0xB6662D3D,
    0x76DC4190, 0x01DB7106, 0x98D220BC, 0xEFD5102A, 0x71B18589, 0x06B6B51F, 0x9FBFE4A5, 0xE8B8D433,
    0x7807C9A2, 0x0FA0F934, 0x9609A88E, 0xE10E9818, 0x7F6A0DBB, 0x086D3D2D, 0x91646C97, 0xE6635C01,
    0x6B6B51F4, 0x1C6C6162, 0x856530D8, 0xF262004E, 0x6C0695ED, 0x1B01A57B, 0x8208F4C1, 0xF50FC457,
    0x63B0D9C6, 0x12B7E950, 0x8BBEB8EA, 0xFCB9887C, 0x62DD1DDF, 0x15DA2D49, 0x8CD37CF3, 0xFBD44C65,
    0x4DB26158, 0x3AB551CE, 0xA3BC0074, 0xD4BB30E2, 0x4ADFA541, 0x3DD895D7, 0xA4D1C46D, 0xD3D6F4FB,
    0x4369E96A, 0x346ED9FC, 0xAD678846, 0xDA60B8D0, 0x44042D73, 0x33031DE5, 0xAA0A4C5F, 0xDD0D7CC9,
    0x5005713C, 0x270241AA, 0xBE0B1010, 0xC90C2086, 0x5768B525, 0x206F85B3, 0xB966D409, 0xCE61E49F,
    0x5EDEF90E, 0x29D9C908, 0xB0D09822, 0xC757A8B4, 0x59B33D17, 0x3EB40D81, 0xB7BD5C3B, 0xC0BA6CAD,
    0xEDB88320, 0x9ABFB3B6, 0x03B6E20C, 0x74B1D29A, 0xEAD54739, 0x9DD277AF, 0x04DB2615, 0x73DC1683,
    0xE3630B12, 0x94643B84, 0x0D6D6A3E, 0x7A6A5AA8, 0xE40ECF0B, 0x9309FF9D, 0x0A00AE27, 0x7D079EB1,
    0xF00F9344, 0x8708A2D2, 0x1E01F268, 0x6906C2FE, 0xF762575D, 0x806567CB, 0x196C3671, 0x6E6B06E7,
    0xFED41B76, 0x89D32BE0, 0x10DA7A5A, 0x67DD4ACC, 0xF9B9DF6F, 0x8EBEEFF9, 0x17B7BE43, 0x60B08ED5,
    0xD6D6A3E8, 0xA1D1937E, 0x38D8C2C4, 0x4FDFF252, 0xD1BB67F1, 0xA6BC5767, 0x3FB506DD, 0x48B2364B,
    0xD80D2BDA, 0xAF0A1B4C, 0x36034AF6, 0x41047A60, 0xDF60EFC3, 0xA867DF55, 0x316E8EEF, 0x46690E79,
    0xCB51B38C, 0xBC63831A, 0x256FD2A0, 0x5268E236, 0xCC0C7795, 0xBB0B4703, 0x220214B9, 0x5505262F,
    0xC5B63BBE, 0xB2BD0B28, 0x2BB45A92, 0x5CB36A04, 0xC2D7FFA7, 0xB5D0CF31, 0x2CD99E8B, 0x5BDEAE1D,
    0x9B6472B0, 0xECE3F226, 0x756AA39C, 0x026D930A, 0x9C0906A9, 0xEB0E363F, 0x72076885, 0x05000713,
    0x95BF4882, 0xE2B87A14, 0x7BB12BAE, 0x0CB61B38, 0x92D28E9B, 0xE5D5BE0D, 0x7CDCEFB7, 0x0BDBDF21,
    0x86D3D294, 0xF1D4E242, 0x68DDB3F8, 0x1FDA836E, 0x81BE16CD, 0xF6B9265B, 0x6FB077E1, 0x18B74777,
    0x88085AE0, 0xF10F6A70, 0x66063BCA, 0x11010B5C, 0x8F659EFF, 0xF862AE69, 0x616BFFD3, 0x166CCF45,
    0xA00AE278, 0xD70DD2EE, 0x4E048354, 0x3903B3C2, 0xA7672661, 0xD06016F7, 0x4969474D, 0x3E6E77DB,
    0xAED16A4A, 0xD9D65ADC, 0x40DF0B66, 0x37D83BF0, 0xA9BCAE53, 0xDEBB9EC5, 0x47B2CF7F, 0x30B5FFE9,
    0xBDBDF91C, 0xCABACD8A, 0x53B39E30, 0x24BCA3A6, 0xBAD03B05, 0xCDD706A3, 0x54DE57E9, 0x23D967BF,
    0xB366722E, 0xC4614AB8, 0x5D381B02, 0x2B6F2B94, 0xB4CBBE37, 0xC3CC8EA1, 0x5A0DDF1B, 0x2D02ED8D,
)


def _make_crc_subtable(seed: int) -> list[int]:
    """Build the 256-entry CRC lookup subtable using Joymax's exact polynomial table."""
    idx = seed & 0xFF
    if idx == 0:
        idx = 1
    poly = _CRC_POLYS[idx]

    sub: list[int] = []
    for i in range(256):
        c = i
        for _ in range(8):
            c = ((c >> 1) ^ poly) if (c & 1) else (c >> 1)
        sub.append(c)
    return sub


def _gen_value(val: int) -> int:
    """Advance Silkroad's 32-bit LFSR used for CountByte initialization."""
    val &= 0xFFFFFFFF
    for _ in range(32):
        v = (((((((((((val >> 2) ^ val) >> 2) ^ val) >> 1) ^ val) >> 1) ^ val) >> 1) ^ val) & 1)
        val = ((((val >> 1) | ((val & 1) << 31)) & 0xFFFFFFFE) | v) & 0xFFFFFFFF
    return val


def _key_transform(lo: int, hi: int, key: int, key_byte: int) -> bytes:
    """Apply Joymax's 8-byte key scramble transformation."""
    b = bytearray(struct.pack("<II", lo & 0xFFFFFFFF, hi & 0xFFFFFFFF))
    k = (key & 0xFF, (key >> 8) & 0xFF, (key >> 16) & 0xFF, (key >> 24) & 0xFF)
    kb = key_byte & 0xFF
    for i in range(8):
        b[i] ^= (b[i] + k[i & 3] + kb) & 0xFF
    return bytes(b)


def _bf_encrypt_le(key_bytes: bytes, data: bytes) -> bytes:
    """Encrypt bytes with Silkroad's little-endian Blowfish ECB block order."""
    rem = len(data) % 8
    if rem:
        data = data + (b"\x00" * (8 - rem))
    swapped = b"".join(data[i : i + 4][::-1] for i in range(0, len(data), 4))
    enc = Blowfish.new(key_bytes, Blowfish.MODE_ECB).encrypt(swapped)
    return b"".join(enc[i : i + 4][::-1] for i in range(0, len(enc), 4))


def _bf_decrypt_le(key_bytes: bytes, data: bytes) -> bytes:
    """Decrypt bytes with Silkroad's little-endian Blowfish ECB block order."""
    swapped = b"".join(data[i : i + 4][::-1] for i in range(0, len(data), 4))
    dec = Blowfish.new(key_bytes, Blowfish.MODE_ECB).decrypt(swapped)
    return b"".join(dec[i : i + 4][::-1] for i in range(0, len(dec), 4))


class SilkroadSecurity:
    """Implements Silkroad Security (0x5000/0x9000 DH, Blowfish, CountByte, CRC)."""

    def __init__(self) -> None:
        self.use_sec = False
        self.use_bf = False
        self.bf_key: bytes | None = None
        self.count = 0
        self.mut1 = 0
        self.mut2 = 0
        self.crc_tbl: list[int] | None = None
        self._hs_base = 0
        self._secret_k = 0
        self._handshake_complete = False

    def setup_security_bytes(self, count_seed: int, crc_seed: int) -> None:
        s = count_seed if count_seed != 0 else 0x9ABFB3B6
        a = s = _gen_value(s)
        b = s = _gen_value(s)
        c = s = _gen_value(s)
        d = s = _gen_value(s)
        m1 = (a ^ b) & 0xFF
        m2 = (d ^ c) & 0xFF
        self.mut1 = m1 if m1 else 1
        self.mut2 = m2 if m2 else 1
        self.count = self.mut1 ^ self.mut2
        self.crc_tbl = _make_crc_subtable(crc_seed)
        self.use_sec = True

    def _next_count(self) -> int:
        al = (~self.count) & 0xFF
        al = (al + self.mut1) & 0xFF
        al = (al * self.mut2) & 0xFF
        cl = ((al >> 4) ^ al) & 0xFF
        self.count = cl
        return cl

    def _calc_crc(self, raw_pkt: bytearray) -> int:
        assert self.crc_tbl is not None
        crc = 0xFFFFFFFF
        tbl = self.crc_tbl
        for b in raw_pkt:
            crc = (crc >> 8) ^ tbl[(b ^ crc) & 0xFF]
        return (
            (crc & 0xFF)
            + ((crc >> 8) & 0xFF)
            + ((crc >> 16) & 0xFF)
            + ((crc >> 24) & 0xFF)
        ) & 0xFF

    def handle_handshake_packet(self, payload: bytes) -> bytes | None:
        """Process server 0x5000 packet; returns 0x5000 or 0x9000 reply frame(s)."""
        flag = payload[0]
        off = 1

        if flag == 0x10:
            # Finalize session Blowfish key & send 0x9000
            self.bf_key = _key_transform(
                self._hs_base & 0xFFFFFFFF,
                self._hs_base >> 32,
                self._secret_k,
                3,
            )
            self.use_bf = True
            self._handshake_complete = True
            return self.pack(OP_HANDSHAKE_ACCEPT, b"", encrypted=False)

        if flag & 0x02:
            self.bf_key = payload[off : off + 8]
            off += 8
            self.use_bf = True

        if flag & 0x04:
            c_seed, crc_seed = struct.unpack_from("<II", payload, off)
            off += 8
            self.setup_security_bytes(c_seed, crc_seed)

        if flag & 0x08:
            hs_base, g, mod_p, pub_a = struct.unpack_from("<QIII", payload, off)
            off += 20
            priv = random.randint(0x10000, 0x7FFFFFFF)
            pub_b = pow(g, priv, mod_p)
            secret_k = pow(pub_a, priv, mod_p)
            self._hs_base = hs_base
            self._secret_k = secret_k

            key1 = _key_transform(pub_a, pub_b, secret_k, secret_k & 3)
            challenge_plain = _key_transform(pub_b, pub_a, secret_k, pub_b & 7)
            challenge_enc = _bf_encrypt_le(key1, challenge_plain)
            return self.pack(
                OP_HANDSHAKE,
                struct.pack("<I8s", pub_b, challenge_enc),
                encrypted=False,
            )

        self._handshake_complete = True
        return self.pack(OP_HANDSHAKE_ACCEPT, b"", encrypted=False)

    def pack(self, opcode: int, payload: bytes, encrypted: bool = False) -> bytes:
        size = len(payload)
        encrypt_now = bool(encrypted and self.use_bf and self.bf_key is not None)
        size_word = size | (0x8000 if encrypt_now else 0)
        pkt = bytearray(struct.pack("<HHBB", size_word, opcode, 0, 0) + payload)
        if self.use_sec:
            pkt[4] = self._next_count()
            pkt[5] = self._calc_crc(pkt)
        if encrypt_now:
            assert self.bf_key is not None
            enc = _bf_encrypt_le(self.bf_key, bytes(pkt[2:]))
            return bytes(pkt[:2]) + enc
        return bytes(pkt)

    def unpack_frame(self, raw_frame: bytes) -> tuple[int, bytes]:
        """Decrypt/parse one complete Silkroad frame into (opcode, payload)."""
        size_word = struct.unpack_from("<H", raw_frame, 0)[0]
        is_enc = bool(size_word & 0x8000)
        size = size_word & 0x7FFF
        if is_enc and self.bf_key is not None:
            body = _bf_decrypt_le(self.bf_key, raw_frame[2:])
            opcode = struct.unpack_from("<H", body, 0)[0]
            return opcode, body[4 : 4 + size]
        opcode = struct.unpack_from("<H", raw_frame, 2)[0]
        return opcode, raw_frame[6 : 6 + size]


class PacketReader:
    """Sequential binary reader matching Silkroad packet encoding."""

    def __init__(self, data: bytes) -> None:
        self.data = data
        self.pos = 0

    def remaining(self) -> int:
        return len(self.data) - self.pos

    def u8(self) -> int:
        v = self.data[self.pos]
        self.pos += 1
        return v

    def u16(self) -> int:
        v = struct.unpack_from("<H", self.data, self.pos)[0]
        self.pos += 2
        return v

    def u32(self) -> int:
        v = struct.unpack_from("<I", self.data, self.pos)[0]
        self.pos += 4
        return v

    def u64(self) -> int:
        v = struct.unpack_from("<Q", self.data, self.pos)[0]
        self.pos += 8
        return v

    def ascii(self) -> str:
        n = self.u16()
        s = self.data[self.pos : self.pos + n].decode("latin1", errors="replace")
        self.pos += n
        return s

    def utf16(self) -> str:
        n = self.u16()
        raw = self.data[self.pos : self.pos + n * 2]
        self.pos += n * 2
        return raw.decode("utf-16-le", errors="replace")


def pack_ascii(text: str) -> bytes:
    raw = text.encode("latin1", errors="replace")
    return struct.pack("<H", len(raw)) + raw


def pack_utf16(text: str) -> bytes:
    raw = text.encode("utf-16-le")
    return struct.pack("<H", len(text)) + raw


class SroSocket:
    """Buffered Silkroad TCP socket with 0x5000 handshake and 0x600D reassembly."""

    def __init__(self, host: str, port: int, timeout: float = 8.0) -> None:
        self.sock = socket.create_connection((host, port), timeout=timeout)
        self.sock.settimeout(timeout)
        self.sec = SilkroadSecurity()
        self._buf = bytearray()
        self._massive_op = 0
        self._massive_expected = 0
        self._massive_chunks: list[bytes] = []

    def close(self) -> None:
        try:
            self.sock.close()
        except OSError:
            pass

    def send(self, opcode: int, payload: bytes = b"", encrypted: bool = False) -> None:
        frame = self.sec.pack(opcode, payload, encrypted=encrypted)
        self.sock.sendall(frame)

    def _read_raw_frame(self, timeout: float | None = None) -> tuple[int, bytes] | None:
        if timeout is not None:
            self.sock.settimeout(timeout)
        while True:
            if len(self._buf) >= 6:
                size_word = struct.unpack_from("<H", self._buf, 0)[0]
                is_enc = bool(size_word & 0x8000)
                payload_len = size_word & 0x7FFF
                body_len = 4 + payload_len
                if is_enc and self.sec.use_bf:
                    rem = body_len % 8
                    if rem:
                        body_len += 8 - rem
                total_len = 2 + body_len
                if len(self._buf) >= total_len:
                    raw_frame = bytes(self._buf[:total_len])
                    del self._buf[:total_len]
                    return self.sec.unpack_frame(raw_frame)

            chunk = self.sock.recv(8192)
            if not chunk:
                return None
            self._buf.extend(chunk)

    def handshake(self) -> None:
        """Complete 0x5000 / 0x9000 security handshake with server."""
        while not self.sec._handshake_complete:
            pkt = self._read_raw_frame()
            if pkt is None:
                raise ConnectionError("Server closed connection during security handshake.")
            op, data = pkt
            if op == OP_HANDSHAKE:
                reply = self.sec.handle_handshake_packet(data)
                if reply:
                    self.sock.sendall(reply)
            else:
                raise RuntimeError(f"Unexpected opcode {op:#06x} during handshake.")

    def next_packet(self, timeout: float | None = None) -> tuple[int, bytes] | None:
        """Read next logical packet (reassembling 0x600D massive packets)."""
        while True:
            pkt = self._read_raw_frame(timeout=timeout)
            if pkt is None:
                return None
            op, data = pkt
            if op != OP_MASSIVE:
                return op, data

            mode = data[0]
            if mode == 1:
                count, inner_op = struct.unpack_from("<HH", data, 1)
                self._massive_op = inner_op
                self._massive_expected = count
                self._massive_chunks = []
            elif mode == 0:
                self._massive_chunks.append(data[1:])
                if len(self._massive_chunks) >= self._massive_expected:
                    combined = b"".join(self._massive_chunks)
                    inner_op = self._massive_op
                    self._massive_chunks = []
                    return inner_op, combined


@dataclass
class BridgeConfig:
    """Connection parameters for the Live GM Agent Bridge."""

    gateway_host: str = "127.0.0.1"
    gateway_port: int = 15779
    locale: int = 22
    client_version: int = 188
    shard_id: int = 0
    username: str = "gmbridge"
    password: str = "gmbridge123"
    char_name: str = "AdminBridge"
    keep_connected: bool = True


@dataclass
class TeleportResult:
    """Outcome reported by LiveGmBridge.teleport_live()."""

    ok: bool
    mode: str  # "live_gm" | "target_offline"
    message: str
    gm_commands: list[str]
    target_recalled: bool = False


def format_wp_command(region_id: int, x: float, y: float, z: float) -> str:
    """Format a vSRO GM /WP command with RegionID (unsigned 16-bit) and X/Y/Z."""
    unsigned_reg = int(region_id) & 0xFFFF
    return f"/WP {unsigned_reg} {int(round(x))} {int(round(y))} {int(round(z))}"


def parse_chat_or_notice(opcode: int, data: bytes) -> dict[str, Any] | None:
    """Decode incoming 0x3026 chat, 0x300C notice, or 0xB010 GM response packets."""
    try:
        r = PacketReader(data)
        if opcode == OP_NOTICE:
            # 0x300C: u8 type + utf16/ascii message depending on type
            kind = r.u8() if r.remaining() >= 1 else 0
            msg = ""
            if r.remaining() >= 2:
                msg = r.utf16()
            return {"kind": "notice", "chat_type": CHAT_NOTICE, "sender": "SYSTEM", "text": msg, "raw_type": kind}
        if opcode == OP_CHAT_RECV:
            ctype = r.u8()
            sender = ""
            if ctype in (CHAT_ALL, CHAT_GM_PINK):
                uid = r.u32() if r.remaining() >= 4 else 0
                sender = f"UID:{uid}"
            elif ctype in (CHAT_WHISPER, CHAT_PARTY, CHAT_GUILD, CHAT_GLOBAL, CHAT_UNION):
                sender = r.ascii() if r.remaining() >= 2 else ""
            elif ctype == CHAT_NOTICE:
                sender = "NOTICE"
            msg = r.utf16() if r.remaining() >= 2 else ""
            return {
                "kind": "chat",
                "chat_type": ctype,
                "label": CHAT_TYPE_LABELS.get(ctype, f"Type {ctype}"),
                "sender": sender,
                "text": msg,
            }
        if opcode == OP_GM_CMD_RES and len(data) >= 3:
            res, cmd_id = struct.unpack_from("<BH", data, 0)
            extra = data[3:]
            return {
                "kind": "gm_res",
                "ok": res == 1,
                "result_code": res,
                "cmd_id": cmd_id,
                "extra_hex": extra.hex(),
            }
    except Exception:
        return None
    return None


class LiveGmBridge:
    """Maintains an AgentServer GM session to execute live GM commands and chat/notices."""

    def __init__(self, log_fn: Callable[[str], None] | None = None) -> None:
        self._lock = threading.Lock()
        self._agent: SroSocket | None = None
        self._cfg: BridgeConfig | None = None
        self._in_world = False
        self._chat_idx = 0
        self._last_ping = 0.0
        self._log_fn = log_fn
        self._events: list[dict[str, Any]] = []

    def _log(self, msg: str) -> None:
        if self._log_fn:
            try:
                self._log_fn(msg)
            except Exception:
                pass

    def is_connected(self) -> bool:
        return self._agent is not None and self._in_world

    def disconnect(self) -> None:
        with self._lock:
            self._disconnect_unlocked()

    def _disconnect_unlocked(self) -> None:
        if self._agent is not None:
            self._agent.close()
        self._agent = None
        self._in_world = False
        self._cfg = None

    def _ensure_connected_unlocked(self, cfg: BridgeConfig) -> SroSocket:
        if (
            self._agent is not None
            and self._in_world
            and self._cfg is not None
            and self._cfg == cfg
        ):
            # Drain any pending incoming packets and verify socket is still alive
            try:
                self._drain_agent(self._agent, timeout=0.05)
                if time.monotonic() - self._last_ping > 4.0:
                    self._agent.send(OP_PING, b"")
                    self._last_ping = time.monotonic()
                return self._agent
            except Exception:
                self._disconnect_unlocked()

        self._disconnect_unlocked()
        agent = self._connect_gateway_and_agent(cfg)
        self._agent = agent
        self._cfg = cfg
        self._in_world = True
        self._last_ping = time.monotonic()
        return agent

    def _record_packet(self, op: int, data: bytes) -> None:
        ev = parse_chat_or_notice(op, data)
        if ev is not None:
            ev["ts"] = time.strftime("%H:%M:%S")
            self._events.append(ev)
            if len(self._events) > 500:
                self._events = self._events[-400:]

    def pop_events(self) -> list[dict[str, Any]]:
        """Drain and return buffered chat/notice/GM-response events."""
        with self._lock:
            out = list(self._events)
            self._events.clear()
            return out

    def _drain_agent(self, agent: SroSocket, timeout: float = 0.25) -> list[tuple[int, bytes]]:
        """Read all immediately queued packets; reply to spawn confirm if triggered."""
        pkts: list[tuple[int, bytes]] = []
        deadline = time.monotonic() + timeout
        while True:
            rem = deadline - time.monotonic()
            if rem <= 0:
                break
            try:
                pkt = agent.next_packet(timeout=min(rem, 0.12))
            except socket.timeout:
                break
            if pkt is None:
                raise ConnectionError("AgentServer closed connection.")
            op, data = pkt
            pkts.append((op, data))
            self._record_packet(op, data)
            if op == OP_WARP_START:
                agent.send(OP_WARP_ACCEPT, b"")
            elif op == OP_CHAR_DATA_END:
                agent.send(OP_SPAWN_CONFIRM, b"")
            elif op == OP_AGENT_DISCONNECT:
                raise ConnectionError("AgentServer disconnected the bridge session.")
        return pkts

    def _connect_gateway_and_agent(self, cfg: BridgeConfig) -> SroSocket:
        # 1) Gateway handshake & shard lookup
        gw = SroSocket(cfg.gateway_host, cfg.gateway_port, timeout=8.0)
        try:
            gw.handshake()
            gw.send(OP_IDENTITY, pack_ascii("SR_Client") + b"\x00")
            # Wait for Gateway 0x2001 response
            self._wait_for(gw, {OP_IDENTITY}, timeout=5.0)

            gw.send(
                OP_PATCH_REQ,
                struct.pack("<B", cfg.locale)
                + pack_ascii("SR_Client")
                + struct.pack("<I", cfg.client_version),
                encrypted=True,
            )
            self._wait_for(gw, {OP_PATCH_RES}, timeout=5.0)

            gw.send(OP_SHARD_LIST_REQ, b"", encrypted=True)
            _, shard_raw = self._wait_for(gw, {OP_SHARD_LIST_RES}, timeout=5.0)
            shards = self._parse_shard_list(shard_raw)
            if not shards:
                raise RuntimeError("GatewayServer returned no active shards.")
            shard_id = cfg.shard_id if cfg.shard_id in shards else next(iter(shards))

            gw.send(
                OP_LOGIN_REQ,
                struct.pack("<B", cfg.locale)
                + pack_ascii(cfg.username)
                + pack_ascii(cfg.password)
                + struct.pack("<H", shard_id),
                encrypted=True,
            )
            op_login, login_raw = self._wait_for(
                gw, {OP_LOGIN_RES, OP_CAPTCHA_PROMPT}, timeout=8.0
            )
            if op_login == OP_CAPTCHA_PROMPT:
                gw.send(OP_CAPTCHA_SUBMIT, pack_ascii(""), encrypted=False)
                _, cap_res = self._wait_for(gw, {0xA323}, timeout=5.0)
                if not cap_res or cap_res[0] != 1:
                    raise RuntimeError(
                        "Gateway requires a non-empty image captcha (IBUV); set IBUVStringSize=0 in server.cfg."
                    )
                _, login_raw = self._wait_for(gw, {OP_LOGIN_RES}, timeout=8.0)
            session_id, agent_ip, agent_port = self._parse_login_response(
                login_raw, cfg.gateway_host
            )
        finally:
            gw.close()

        # 2) AgentServer auth + character enter world
        # Connect through the same interface/IP family as GatewayServer so AgentServer
        # sees the exact same source IP (e.g. 127.0.0.1 vs LAN IP 192.168.1.126).
        target_agent_host = (
            cfg.gateway_host
            if cfg.gateway_host in ("127.0.0.1", "localhost", "::1")
            else agent_ip
        )
        try:
            ag = SroSocket(target_agent_host, agent_port, timeout=8.0)
        except OSError:
            ag = SroSocket(agent_ip, agent_port, timeout=8.0)

        try:
            ag.handshake()
            ag.send(OP_IDENTITY, pack_ascii("SR_Client") + b"\x00")
            self._wait_for(ag, {OP_IDENTITY}, timeout=5.0)

            ag.send(
                OP_AGENT_AUTH_REQ,
                struct.pack("<I", session_id)
                + pack_ascii(cfg.username)
                + pack_ascii(cfg.password)
                + struct.pack("<B", cfg.locale)
                + b"\x00\x00\x00\x00\x00\x00",
                encrypted=True,
            )
            _, auth_raw = self._wait_for(ag, {OP_AGENT_AUTH_RES}, timeout=5.0)
            if not auth_raw or auth_raw[0] != 1:
                err = auth_raw[1] if len(auth_raw) > 1 else 0
                raise RuntimeError(f"AgentServer auth rejected (code={err}).")

            chars = self._request_char_list(ag)
            if cfg.char_name not in chars:
                self._create_gm_char(ag, cfg.char_name)
                chars = self._request_char_list(ag)
                if cfg.char_name not in chars:
                    raise RuntimeError(
                        f"Failed to create GM bridge character '{cfg.char_name}'."
                    )

            ag.send(OP_CHAR_SELECT_REQ, pack_ascii(cfg.char_name))
            _, sel_raw = self._wait_for(ag, {OP_CHAR_SELECT_RES}, timeout=6.0)
            if not sel_raw or sel_raw[0] != 1:
                err = sel_raw[1] if len(sel_raw) > 1 else 0
                raise RuntimeError(
                    f"Failed selecting '{cfg.char_name}' (code={err})."
                )

            # Wait for character data end, then confirm spawn once (never on 0x3020!)
            self._wait_for(ag, {OP_CHAR_DATA_END}, timeout=8.0)
            ag.send(OP_SPAWN_CONFIRM, b"")

            self._drain_agent(ag, timeout=0.35)
            return ag
        except Exception:
            ag.close()
            raise

    @staticmethod
    def _wait_for(
        sock: SroSocket, expected: set[int], timeout: float = 6.0
    ) -> tuple[int, bytes]:
        deadline = time.monotonic() + timeout
        while True:
            rem = deadline - time.monotonic()
            if rem <= 0:
                ops = ", ".join(hex(o) for o in sorted(expected))
                raise TimeoutError(f"Timed out waiting for server opcode ({ops}).")
            pkt = sock.next_packet(timeout=rem)
            if pkt is None:
                raise ConnectionError("Server closed connection unexpectedly.")
            op, data = pkt
            if op in expected:
                return op, data

    @staticmethod
    def _parse_shard_list(data: bytes) -> dict[int, str]:
        r = PacketReader(data)
        while r.remaining() > 0 and r.u8() == 1:
            _div_id = r.u8()
            _div_name = r.ascii()
        shards: dict[int, str] = {}
        while r.remaining() > 0 and r.u8() == 1:
            shard_id = r.u16()
            shard_name = r.ascii()
            _cur_u = r.u16()
            _max_u = r.u16()
            _state = r.u8()
            _div_id = r.u8()
            shards[shard_id] = shard_name
        return shards

    @staticmethod
    def _parse_login_response(data: bytes, fallback_host: str) -> tuple[int, str, int]:
        r = PacketReader(data)
        res = r.u8()
        if res == 1:
            session_id = r.u32()
            ip = r.ascii() or fallback_host
            port = r.u16()
            return session_id, ip, port
        err = r.u8() if r.remaining() > 0 else 0
        reasons = {
            1: "Invalid username or password.",
            2: "Account is blocked/banned.",
            3: "Account is already logged in.",
            4: "Server is full or inspecting.",
            5: "Server connection limit reached.",
        }
        raise RuntimeError(reasons.get(err, f"Gateway login failed (error code {err})."))

    def _request_char_list(self, ag: SroSocket) -> list[str]:
        ag.send(OP_CHAR_ACTION_REQ, struct.pack("<B", 2))
        _, raw = self._wait_for(ag, {OP_CHAR_ACTION_RES}, timeout=6.0)
        r = PacketReader(raw)
        action = r.u8()
        result = r.u8()
        if action != 2 or result != 1:
            raise RuntimeError(f"Character list failed (action={action}, result={result}).")
        count = r.u8()
        names: list[str] = []
        for _ in range(count):
            _model = r.u32()
            name = r.ascii()
            names.append(name)
            _scale = r.u8()
            _lvl = r.u8()
            _exp = r.u64()
            _str = r.u16()
            _int = r.u16()
            _stat = r.u16()
            _hp = r.u32()
            _mp = r.u32()
            is_del = r.u8()
            if is_del:
                _del_min = r.u32()
            _guild = r.u8()
            guild_rename = r.u8()
            if guild_rename:
                _old_g = r.ascii()
            _acad = r.u8()
            item_cnt = r.u8()
            for _ in range(item_cnt):
                _item_id = r.u32()
                _plus = r.u8()
            avatar_cnt = r.u8()
            for _ in range(avatar_cnt):
                _av_id = r.u32()
                _av_plus = r.u8()
        return names

    def _create_gm_char(self, ag: SroSocket, char_name: str) -> None:
        payload = (
            struct.pack("<B", 1)
            + pack_ascii(char_name)
            + struct.pack("<IBIIII", 1907, 34, 3637, 3638, 3639, 3632)
        )
        ag.send(OP_CHAR_ACTION_REQ, payload)
        _, raw = self._wait_for(ag, {OP_CHAR_ACTION_RES}, timeout=8.0)
        action, result = raw[0], raw[1]
        if action != 1 or result != 1:
            err = raw[2] if len(raw) > 2 else 0
            raise RuntimeError(
                f"Character creation '{char_name}' rejected (code={err})."
            )

    def _send_wp_unlocked(
        self,
        ag: SroSocket,
        region_id: int,
        x: float,
        y: float,
        z: float,
        world_id: int = 1,
    ) -> None:
        unsigned_reg = int(region_id) & 0xFFFF
        payload = struct.pack(
            "<HHfffH",
            GM_CMD_WP,
            unsigned_reg,
            float(x),
            float(y),
            float(z),
            int(world_id) & 0xFFFF,
        )
        ag.send(OP_GM_CMD_REQ, payload)

        deadline = time.monotonic() + 5.0
        wp_acked = False
        while time.monotonic() < deadline:
            rem = min(deadline - time.monotonic(), 0.45)
            if rem <= 0:
                break
            try:
                pkt = ag.next_packet(timeout=rem)
            except socket.timeout:
                if wp_acked:
                    break
                continue
            if pkt is None:
                raise ConnectionError("AgentServer closed connection during /WP.")
            op, data = pkt
            if op == OP_GM_CMD_RES and len(data) >= 3:
                res, cmd_id = struct.unpack_from("<BH", data, 0)
                if cmd_id == GM_CMD_WP:
                    if res != 1:
                        err = data[3] if len(data) > 3 else 0
                        raise RuntimeError(
                            f"GM /WP command rejected by GameServer (code={err})."
                        )
                    wp_acked = True
            elif op == OP_WARP_START:
                ag.send(OP_WARP_ACCEPT, b"")
            elif op == OP_CHAR_DATA_END:
                ag.send(OP_SPAWN_CONFIRM, b"")
                break
            elif op == OP_AGENT_DISCONNECT:
                raise ConnectionError("AgentServer disconnected session.")

        # Settle spawn packets briefly
        self._drain_agent(ag, timeout=0.25)

    def _send_gm_cmd_unlocked(
        self,
        ag: SroSocket,
        cmd_id: int,
        body: bytes = b"",
        wait_timeout: float = 0.55,
    ) -> dict[str, Any] | None:
        """Send a 0x7010 GM sub-command and drain AgentServer replies/warps."""
        payload = struct.pack("<H", cmd_id) + body
        ag.send(OP_GM_CMD_REQ, payload)

        cmd_res: dict[str, Any] | None = None
        deadline = time.monotonic() + wait_timeout
        while time.monotonic() < deadline:
            rem = deadline - time.monotonic()
            if rem <= 0:
                break
            try:
                pkt = ag.next_packet(timeout=min(rem, 0.2))
            except socket.timeout:
                if cmd_res is not None:
                    break
                continue
            if pkt is None:
                raise ConnectionError("AgentServer closed connection during GM command.")
            op, data = pkt
            self._record_packet(op, data)
            if op == OP_WARP_START:
                ag.send(OP_WARP_ACCEPT, b"")
            elif op == OP_CHAR_DATA_END:
                ag.send(OP_SPAWN_CONFIRM, b"")
            elif op == OP_AGENT_DISCONNECT:
                raise ConnectionError("AgentServer disconnected session.")
            elif op == OP_GM_CMD_RES and len(data) >= 3:
                res, r_cmd = struct.unpack_from("<BH", data, 0)
                if r_cmd == cmd_id:
                    cmd_res = {"ok": res == 1, "code": res, "err": data[3] if len(data) > 3 else 0}
        return cmd_res

    def _send_recall_user_unlocked(self, ag: SroSocket, target_char_name: str) -> None:
        """Send 0x7010 RecallUser and drain brief GameServer packets."""
        res = self._send_gm_cmd_unlocked(
            ag, GM_CMD_RECALL_USER, pack_ascii(target_char_name), wait_timeout=0.45
        )
        if res and not res["ok"]:
            self._log(f"RecallUser returned result={res['code']} err={res['err']}")

    def test_connection(self, cfg: BridgeConfig) -> str:
        """Verify Gateway -> Agent -> Character spawn handshake cleanly."""
        with self._lock:
            self._ensure_connected_unlocked(cfg)
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        return f"GM Bridge ready as '{cfg.char_name}' ({cfg.gateway_host}:{cfg.gateway_port})."

    def poll_events(self, cfg: BridgeConfig, timeout: float = 0.25) -> list[dict[str, Any]]:
        """Connect if needed, keepalive ping, drain chat/notice packets, and return new events."""
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._drain_agent(ag, timeout=timeout)
            out = list(self._events)
            self._events.clear()
            return out

    def send_chat(
        self,
        cfg: BridgeConfig,
        text: str,
        chat_type: int = CHAT_ALL,
        target_char: str = "",
    ) -> str:
        """Send 0x7025 chat (All, Whisper, GM Pink, Global, Notice)."""
        msg = text.strip()
        if not msg:
            raise ValueError("Message cannot be empty.")
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._chat_idx = (self._chat_idx + 1) & 0xFF
            if chat_type == CHAT_WHISPER:
                tgt = target_char.strip()
                if not tgt:
                    raise ValueError("Whisper requires a target character name.")
                payload = struct.pack("<BB", chat_type, self._chat_idx) + pack_ascii(tgt) + pack_utf16(msg)
            else:
                payload = struct.pack("<BB", chat_type, self._chat_idx) + pack_utf16(msg)
            ag.send(OP_CHAT_REQ, payload)
            self._drain_agent(ag, timeout=0.3)
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        label = CHAT_TYPE_LABELS.get(chat_type, f"Type {chat_type}")
        return f"Sent [{label}]: {msg}"

    def send_notice(self, cfg: BridgeConfig, text: str) -> str:
        """Broadcast server-wide yellow Notice (0x7025 type 0x07)."""
        return self.send_chat(cfg, text, chat_type=CHAT_NOTICE)

    def _run_target_char_cmd(
        self, cfg: BridgeConfig, cmd_id: int, cmd_label: str, char_name: str, wait_timeout: float = 0.6
    ) -> str:
        name = char_name.strip()
        if not name:
            raise ValueError("Character name cannot be empty.")
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            res = self._send_gm_cmd_unlocked(ag, cmd_id, pack_ascii(name), wait_timeout=wait_timeout)
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        if res and not res["ok"]:
            raise RuntimeError(f"/{cmd_label} '{name}' rejected (code={res['code']}, err={res['err']}).")
        return f"Executed /{cmd_label} {name}."

    def find_user(self, cfg: BridgeConfig, char_name: str) -> str:
        return self._run_target_char_cmd(cfg, GM_CMD_FIND_USER, "FINDUSER", char_name, wait_timeout=0.7)

    def move_to_user(self, cfg: BridgeConfig, char_name: str) -> str:
        return self._run_target_char_cmd(cfg, GM_CMD_MOVE_TO_USER, "MOVETOUSER", char_name, wait_timeout=0.9)

    def send_to_town(self, cfg: BridgeConfig, char_name: str) -> str:
        return self._run_target_char_cmd(cfg, GM_CMD_TO_TOWN, "TOTOWN", char_name)

    def recall_user(self, cfg: BridgeConfig, char_name: str) -> str:
        return self._run_target_char_cmd(cfg, GM_CMD_RECALL_USER, "RECALLUSER", char_name)

    def recall_guild(self, cfg: BridgeConfig, guild_name: str) -> str:
        return self._run_target_char_cmd(cfg, GM_CMD_RECALL_GUILD, "RECALLGUILD", guild_name)

    def kick_or_ban_user(self, cfg: BridgeConfig, char_name: str) -> str:
        """Execute /BAN <CharName> (0x000D) to disconnect/ban an online player."""
        return self._run_target_char_cmd(cfg, GM_CMD_BAN, "BAN", char_name)

    def _position_bridge_unlocked(
        self,
        ag: SroSocket,
        target_char: str = "",
        coords: tuple[int, float, float, float, int] | None = None,
    ) -> None:
        if target_char.strip():
            self._send_gm_cmd_unlocked(ag, GM_CMD_MOVE_TO_USER, pack_ascii(target_char.strip()), wait_timeout=0.9)
            self._drain_agent(ag, timeout=0.25)
        elif coords is not None:
            reg, x, y, z, w = coords
            self._send_wp_unlocked(ag, reg, x, y, z, w)

    def spawn_monster(
        self,
        cfg: BridgeConfig,
        mob_ref_id: int,
        count: int = 1,
        target_char: str = "",
        coords: tuple[int, float, float, float, int] | None = None,
    ) -> str:
        """Warp AdminBridge to target player/coords (optional) and spawn monsters via 0x000C."""
        cnt = max(1, min(250, int(count)))
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._position_bridge_unlocked(ag, target_char=target_char, coords=coords)
            body = struct.pack("<IB", int(mob_ref_id) & 0xFFFFFFFF, cnt)
            res = self._send_gm_cmd_unlocked(ag, GM_CMD_LOAD_MONSTER, body, wait_timeout=0.7)
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        if res and not res["ok"]:
            raise RuntimeError(f"/LOADMONSTER rejected (code={res['code']}, err={res['err']}).")
        where = f"near '{target_char}'" if target_char.strip() else ("at target coords" if coords else "at AdminBridge pos")
        return f"Spawned {cnt}x RefObjID={mob_ref_id} {where}."

    def make_item(
        self,
        cfg: BridgeConfig,
        item_ref_id: int,
        count_or_plus: int = 1,
        target_char: str = "",
        coords: tuple[int, float, float, float, int] | None = None,
    ) -> str:
        """Spawn/drop an item via 0x0007 (u32 RefObjID, u8 CountOrPlus)."""
        val = max(0, min(255, int(count_or_plus)))
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._position_bridge_unlocked(ag, target_char=target_char, coords=coords)
            body = struct.pack("<IB", int(item_ref_id) & 0xFFFFFFFF, val)
            res = self._send_gm_cmd_unlocked(ag, GM_CMD_MAKE_ITEM, body, wait_timeout=0.7)
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        if res and not res["ok"]:
            raise RuntimeError(f"/MAKEITEM rejected (code={res['code']}, err={res['err']}).")
        return f"Executed /MAKEITEM RefObjID={item_ref_id} (param={val})."

    def set_world_time(self, cfg: BridgeConfig, hour: int) -> str:
        hr = max(0, min(23, int(hour)))
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            res = self._send_gm_cmd_unlocked(ag, GM_CMD_SET_TIME, struct.pack("<B", hr))
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        if res and not res["ok"]:
            raise RuntimeError(f"/SETTIME rejected (code={res['code']}, err={res['err']}).")
        return f"Set in-game world time to {hr:02d}:00."

    def toggle_invisible(self, cfg: BridgeConfig) -> str:
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._send_gm_cmd_unlocked(ag, GM_CMD_INVISIBLE, b"")
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        return "Toggled GM Invisible (/INVISIBLE)."

    def toggle_invincible(self, cfg: BridgeConfig) -> str:
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._send_gm_cmd_unlocked(ag, GM_CMD_INVINCIBLE, b"")
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        return "Toggled GM Invincible (/INVINCIBLE)."

    def siege_action(self, cfg: BridgeConfig, action_name: str) -> str:
        key = action_name.strip().upper()
        if key not in SIEGE_ACTION_CODES:
            raise ValueError(f"Unknown Siege action '{action_name}'.")
        sub = SIEGE_ACTION_CODES[key]
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            res = self._send_gm_cmd_unlocked(ag, GM_CMD_SIEGE, struct.pack("<B", sub), wait_timeout=0.8)
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        if res and not res["ok"]:
            raise RuntimeError(f"/SIEGE {key} rejected (code={res['code']}, err={res['err']}).")
        return f"Executed /SIEGE {key}."

    def event_toggle(self, cfg: BridgeConfig, enable: bool, event_idx: int = 0) -> str:
        cmd = GM_CMD_EVENT_ON if enable else GM_CMD_EVENT_OFF
        label = "EVENTON" if enable else "EVENTOFF"
        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            res = self._send_gm_cmd_unlocked(
                ag, cmd, struct.pack("<B", max(0, min(255, int(event_idx))))
            )
            if not cfg.keep_connected:
                self._disconnect_unlocked()
        if res and not res["ok"]:
            raise RuntimeError(f"/{label} rejected (code={res['code']}, err={res['err']}).")
        return f"Executed /{label} (idx={event_idx})."

    def teleport_live(
        self,
        cfg: BridgeConfig,
        target_char_name: str,
        region_id: int,
        x: float,
        y: float,
        z: float,
        world_id: int = 1,
    ) -> TeleportResult:
        """Warp GM bridge session via 0x7010 /WP to target coords, then recall target player immediately."""
        wp_cmd = format_wp_command(region_id, x, y, z)
        recall_cmd = f"/RECALLUSER {target_char_name}"
        commands_sent: list[str] = []

        with self._lock:
            ag = self._ensure_connected_unlocked(cfg)
            self._log(f"Sending 0x7010 WP: {wp_cmd}")
            self._send_wp_unlocked(ag, region_id, x, y, z, world_id)
            commands_sent.append(wp_cmd)

            if target_char_name.strip().lower() != cfg.char_name.strip().lower():
                self._log(f"Sending 0x7010 RecallUser: {recall_cmd}")
                self._send_recall_user_unlocked(ag, target_char_name)
                commands_sent.append(recall_cmd)

            if not cfg.keep_connected:
                self._disconnect_unlocked()

        return TeleportResult(
            ok=True,
            mode="live_gm",
            message=f"GM Bridge executed {wp_cmd} + {recall_cmd} for '{target_char_name}'.",
            gm_commands=commands_sent,
            target_recalled=True,
        )
