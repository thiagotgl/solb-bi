# -*- coding: utf-8 -*-
"""AES-256-CBC (só cifrar) em Python puro, sem bibliotecas externas.
Usado porque o Python portátil do Atualizador não tem o pacote 'cryptography'.
Implementação por tabelas (T-tables); confere com o vetor de teste FIPS-197."""

_SBOX = []
def _init():
    p = q = 1
    sbox = [0] * 256
    while True:
        p = p ^ ((p << 1) & 0xFF) ^ (0x1B if p & 0x80 else 0)
        q ^= q << 1; q ^= q << 2; q ^= q << 4; q &= 0xFF
        if q & 0x80: q ^= 0x09
        x = q ^ ((q << 1) | (q >> 7)) & 0xFF ^ ((q << 2) | (q >> 6)) & 0xFF ^ ((q << 3) | (q >> 5)) & 0xFF ^ ((q << 4) | (q >> 4)) & 0xFF
        sbox[p] = (x ^ 0x63) & 0xFF
        if p == 1: break
    sbox[0] = 0x63
    return sbox
_SBOX = _init()

def _xt(a):
    return ((a << 1) ^ 0x1B) & 0xFF if a & 0x80 else a << 1

_T0 = []; _T1 = []; _T2 = []; _T3 = []
for _s in _SBOX:
    _s2 = _xt(_s); _s3 = _s2 ^ _s
    w = (_s2 << 24) | (_s << 16) | (_s << 8) | _s3
    _T0.append(w)
    _T1.append(((w >> 8) | (w << 24)) & 0xFFFFFFFF)
    _T2.append(((w >> 16) | (w << 16)) & 0xFFFFFFFF)
    _T3.append(((w >> 24) | (w << 8)) & 0xFFFFFFFF)

def _expand(key):
    nk = len(key) // 4
    nr = nk + 6
    w = [int.from_bytes(key[4 * i:4 * i + 4], "big") for i in range(nk)]
    rcon = 1
    for i in range(nk, 4 * (nr + 1)):
        t = w[i - 1]
        if i % nk == 0:
            t = ((t << 8) | (t >> 24)) & 0xFFFFFFFF
            t = (_SBOX[t >> 24] << 24) | (_SBOX[(t >> 16) & 255] << 16) | (_SBOX[(t >> 8) & 255] << 8) | _SBOX[t & 255]
            t ^= rcon << 24
            rcon = _xt(rcon)
        elif nk > 6 and i % nk == 4:
            t = (_SBOX[t >> 24] << 24) | (_SBOX[(t >> 16) & 255] << 16) | (_SBOX[(t >> 8) & 255] << 8) | _SBOX[t & 255]
        w.append(w[i - nk] ^ t)
    return w, nr

def _bloco(w, nr, s0, s1, s2, s3):
    T0, T1, T2, T3, S = _T0, _T1, _T2, _T3, _SBOX
    s0 ^= w[0]; s1 ^= w[1]; s2 ^= w[2]; s3 ^= w[3]
    k = 4
    for _ in range(nr - 1):
        t0 = T0[s0 >> 24] ^ T1[(s1 >> 16) & 255] ^ T2[(s2 >> 8) & 255] ^ T3[s3 & 255] ^ w[k]
        t1 = T0[s1 >> 24] ^ T1[(s2 >> 16) & 255] ^ T2[(s3 >> 8) & 255] ^ T3[s0 & 255] ^ w[k + 1]
        t2 = T0[s2 >> 24] ^ T1[(s3 >> 16) & 255] ^ T2[(s0 >> 8) & 255] ^ T3[s1 & 255] ^ w[k + 2]
        t3 = T0[s3 >> 24] ^ T1[(s0 >> 16) & 255] ^ T2[(s1 >> 8) & 255] ^ T3[s2 & 255] ^ w[k + 3]
        s0, s1, s2, s3 = t0, t1, t2, t3
        k += 4
    r0 = (S[s0 >> 24] << 24 | S[(s1 >> 16) & 255] << 16 | S[(s2 >> 8) & 255] << 8 | S[s3 & 255]) ^ w[k]
    r1 = (S[s1 >> 24] << 24 | S[(s2 >> 16) & 255] << 16 | S[(s3 >> 8) & 255] << 8 | S[s0 & 255]) ^ w[k + 1]
    r2 = (S[s2 >> 24] << 24 | S[(s3 >> 16) & 255] << 16 | S[(s0 >> 8) & 255] << 8 | S[s1 & 255]) ^ w[k + 2]
    r3 = (S[s3 >> 24] << 24 | S[(s0 >> 16) & 255] << 16 | S[(s1 >> 8) & 255] << 8 | S[s2 & 255]) ^ w[k + 3]
    return r0, r1, r2, r3

def aes_encrypt_block(key, bloco16):
    w, nr = _expand(key)
    r = _bloco(w, nr, *[int.from_bytes(bloco16[i:i + 4], "big") for i in (0, 4, 8, 12)])
    return b"".join(x.to_bytes(4, "big") for x in r)

def aes_cbc_encrypt(key, iv, dados):
    """Cifra com padding PKCS#7 (compatível com WebCrypto AES-CBC)."""
    w, nr = _expand(key)
    pad = 16 - len(dados) % 16
    dados = dados + bytes([pad]) * pad
    p0, p1, p2, p3 = [int.from_bytes(iv[i:i + 4], "big") for i in (0, 4, 8, 12)]
    out = bytearray()
    fb = int.from_bytes
    for i in range(0, len(dados), 16):
        p0, p1, p2, p3 = _bloco(w, nr, fb(dados[i:i + 4], "big") ^ p0, fb(dados[i + 4:i + 8], "big") ^ p1,
                                fb(dados[i + 8:i + 12], "big") ^ p2, fb(dados[i + 12:i + 16], "big") ^ p3)
        out += p0.to_bytes(4, "big") + p1.to_bytes(4, "big") + p2.to_bytes(4, "big") + p3.to_bytes(4, "big")
    return bytes(out)

if __name__ == "__main__":
    k = bytes(range(32)); pt = bytes.fromhex("00112233445566778899aabbccddeeff")
    assert aes_encrypt_block(k, pt).hex() == "8ea2b7ca516745bfeafc49904b496089", aes_encrypt_block(k, pt).hex()
    print("AES OK")
