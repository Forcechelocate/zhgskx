# twinBASIC shift intrinsics

twinBASIC BETA 997 added four compiler intrinsics for the operations this
library leans on hardest:

| intrinsic | ordinal | call sites |
| --------- | ------: | ---------: |
| `VBA.Math.ShiftRotateRight` | `#-77` | 117 |
| `VBA.Math.ShiftUnsignedRight` | `#-79` | 96 |
| `VBA.Math.ShiftRotateLeft` | `#-76` | 84 |
| `VBA.Math.ByteSwap` | `#-80` | 13 |

Before them, a rotate under `HasOperators` was a shift pair joined by `Or`,
and the right half needed an `And` mask to keep `>>` from sign-extending:

```vb
lSigma1 = (((lE >> 6) And &H3FFFFFF) Or (lE << 26)) Xor (((lE >> 11) And &H1FFFFF) Or (lE << 21)) Xor (((lE >> 25) And &H7F) Or (lE << 7))
```

The same line now reads:

```vb
lSigma1 = VBA.Math.ShiftRotateRight(lE, 6) Xor VBA.Math.ShiftRotateRight(lE, 11) Xor VBA.Math.ShiftRotateRight(lE, 25)
```

Both sides are the same backend, so every figure below is the intrinsics alone,
not an LLVM gain. For what the backend itself was worth, see [LLVM.md](LLVM.md).

The median across all 60 measurements is 1.05x on the 32-bit build and
1.05x on the 64-bit build.

## Method

12th Gen Intel Core i9-12900K under Windows 11, throughput at 1 MB blocks in
MB/s, public key and KDF work in operations per second. Each figure is the best
of three consecutive runs of that algorithm alone, because this CPU throttles by
roughly half under sustained load.

Rates above 1 GB/s print to two significant figures, so `siphash24` and
`halfsiphash24` cannot resolve a change of this size and both show 1.00x.

## Throughput

| algorithm | before | after | gain | before 64 | after 64 | gain |
| --------- | -----: | ----: | ---: | --------: | -------: | ---: |
| `md5` | 345.1 | 559.7 | 1.62x | 377.9 | 709.5 | 1.88x |
| `sha1` | 398.6 | 407.4 | 1.02x | 457.0 | 408.5 | 0.89x |
| `sha224` | 267.0 | 290.9 | 1.09x | 316.4 | 338.2 | 1.07x |
| `sha256` | 267.9 | 292.1 | 1.09x | 321.2 | 337.2 | 1.05x |
| `sha384` | 223.9 | 246.2 | 1.10x | 467.4 | 522.4 | 1.12x |
| `sha512` | 224.2 | 242.4 | 1.08x | 459.1 | 520.5 | 1.13x |
| `sha3-256` | 64.6 | 75.3 | 1.17x | 97.8 | 110.1 | 1.13x |
| `sha3-512` | 35.5 | 42.1 | 1.19x | 56.0 | 63.1 | 1.13x |
| `shake128` | 77.4 | 87.1 | 1.13x | 118.4 | 131.6 | 1.11x |
| `ripemd160` | 156.1 | 214.4 | 1.37x | 181.9 | 265.8 | 1.46x |
| `blake2s` | 103.8 | 105.3 | 1.01x | 155.1 | 164.2 | 1.06x |
| `blake2b` | 134.5 | 140.0 | 1.04x | 255.7 | 274.7 | 1.07x |
| `blake3` | 243.0 | 240.4 | 0.99x | 505.8 | 517.4 | 1.02x |
| `ascon-hash` | 74.7 | 73.0 | 0.98x | 154.6 | 157.6 | 1.02x |
| `siphash24` | 521.5 | 518.1 | 0.99x | 1843.2 | 1843.2 | 1.00x |
| `halfsiphash24` | 1024 | 1024 | 1.00x | 1228.8 | 1228.8 | 1.00x |
| `hmac-sha256` | 250.5 | 265.3 | 1.06x | 290.2 | 302.5 | 1.04x |
| `cmac-aes128` | 382.9 | 401.1 | 1.05x | 446.2 | 440.3 | 0.99x |
| `ghash` | 822.0 | 841.4 | 1.02x | 194.4 | 260.8 | 1.34x |
| `poly1305` | 57.1 | 58.1 | 1.02x | 68.8 | 65.2 | 0.95x |
| `aes-128-cbc` | 378.8 | 402.7 | 1.06x | 430.1 | 430.3 | 1.00x |
| `aes-128-cbc-dec` | 362.3 | 385.3 | 1.06x | 377.1 | 408.4 | 1.08x |
| `aes-128-ctr` | 385.9 | 400.9 | 1.04x | 449.0 | 450.1 | 1.00x |
| `aes-128-gcm` | 264.1 | 270.4 | 1.02x | 133.7 | 165.1 | 1.23x |
| `aes-128-gcm-dec` | 258.4 | 265.8 | 1.03x | 129.4 | 159.7 | 1.23x |
| `aes-128-gcm-siv` | 234.0 | 245.7 | 1.05x | 123.9 | 154.4 | 1.25x |
| `aes-128-gcm-siv-dec` | 229.8 | 242.3 | 1.05x | 118.9 | 150.1 | 1.26x |
| `aes-128-ccm` | 190.8 | 199.3 | 1.04x | 221.3 | 222.4 | 1.00x |
| `aes-128-ccm-dec` | 185.9 | 196.1 | 1.05x | 215.3 | 216.0 | 1.00x |
| `aes-128-eax` | 191.0 | 201.7 | 1.06x | 223.6 | 224.2 | 1.00x |
| `aes-128-eax-dec` | 190.5 | 197.1 | 1.03x | 216.3 | 217.9 | 1.01x |
| `aes-128-ocb` | 337.7 | 340.1 | 1.01x | 371.6 | 365.2 | 0.98x |
| `aes-128-ocb-dec` | 331.7 | 338.1 | 1.02x | 353.6 | 362.3 | 1.02x |
| `chacha20` | 194.1 | 243.8 | 1.26x | 290.2 | 330.3 | 1.14x |
| `chacha20-poly1305` | 44.0 | 46.5 | 1.06x | 55.2 | 54.5 | 0.99x |
| `chacha20-poly1305-dec` | 38.6 | 41.6 | 1.08x | 47.9 | 48.6 | 1.01x |
| `ascon-aead` | 110.4 | 108.9 | 0.99x | 202.8 | 207.5 | 1.02x |
| `ascon-aead-dec` | 114.1 | 110.9 | 0.97x | 219.9 | 225.1 | 1.02x |
| `tea` | 387.4 | 372.7 | 0.96x | 422.1 | 416.0 | 0.99x |
| `tea-dec` | 337.1 | 329.4 | 0.98x | 332.2 | 344.2 | 1.04x |
| `aes-256-cbc` | 285.3 | 305.0 | 1.07x | 321.8 | 326.8 | 1.02x |
| `aes-256-ctr` | 297.1 | 304.5 | 1.02x | 330.5 | 336.1 | 1.02x |
| `aes-256-gcm` | 217.5 | 223.6 | 1.03x | 120.5 | 147.1 | 1.22x |
| `aes-256-gcm-dec` | 215.8 | 218.9 | 1.01x | 115.9 | 141.7 | 1.22x |

## Bit-sliced modules

| algorithm | before | after | gain | before 64 | after 64 | gain |
| --------- | -----: | ----: | ---: | --------: | -------: | ---: |
| `sha384` | 26.9 | 28.8 | 1.07x | 35.0 | 35.8 | 1.02x |
| `sha512` | 26.9 | 28.7 | 1.07x | 35.0 | 35.8 | 1.02x |
| `sha3-256` | 127.3 | 126.7 | 1.00x | 161.5 | 169.5 | 1.05x |
| `sha3-512` | 72.0 | 71.2 | 0.99x | 93.9 | 97.2 | 1.04x |
| `shake128` | 152.4 | 153.5 | 1.01x | 192.3 | 201.4 | 1.05x |
| `ascon-hash` | 110.6 | 118.3 | 1.07x | 123.9 | 130.2 | 1.05x |
| `ascon-aead` | 168.1 | 175.4 | 1.04x | 198.9 | 208.8 | 1.05x |
| `ascon-aead-dec` | 176.6 | 185.3 | 1.05x | 199.3 | 207.8 | 1.04x |

## Latency

| operation | before | after | gain | before 64 | after 64 | gain |
| --------- | -----: | ----: | ---: | --------: | -------: | ---: |
| `x25519-keygen` | 758.6 | 862.0 | 1.14x | 1616 | 1710 | 1.06x |
| `x25519-derive` | 759.6 | 858.6 | 1.13x | 1605 | 1714 | 1.07x |
| `ed25519-sign` | 218.0 | 247.8 | 1.14x | 469.1 | 499.0 | 1.06x |
| `ed25519-verify` | 219.6 | 249.8 | 1.14x | 468.6 | 500.3 | 1.07x |
| `pbkdf2-sha256` | 496.7 | 514.6 | 1.04x | 686.0 | 699.9 | 1.02x |
| `hkdf-sha256` | 232597 | 242498 | 1.04x | 299223 | 334014 | 1.12x |
| `argon2id` | 915.4 | 928.0 | 1.01x | 1602 | 1574 | 0.98x |
| `scrypt` | 174.3 | 186.3 | 1.07x | 221.6 | 245.6 | 1.11x |

## Spread

min / median / max, as a multiple of the pre-intrinsic figure:

| | 32-bit | 64-bit |
| --- | ---: | ---: |
| all 60 measurements | 0.96x / 1.05x / 1.62x | 0.89x / 1.05x / 1.88x |

## Where it pays

**Variable rotate amounts.** MD5 and RIPEMD-160 are the two algorithms whose
rotate distance comes from a table rather than a literal. The old code could not
fold a constant mask, so it built one at run time just to make the shift
logical:

```vb
lB += (lE << lS) Or ((lE >> (32 - lS)) And ((1& << lS) - 1))
lB += VBA.Math.ShiftRotateLeft(lE, lS)
```

That is the whole reason `md5` leads the table and `ripemd160` follows it.

**Software GF(2^128).** The AES-GCM family gains on the 64-bit build only,
because that is where GHASH has no PCLMULQDQ path and multiplies in software,
leaving it shift-bound. The 32-bit build keeps its assembly thunk and barely
moves.

## Where it does not

A handful of rows came out slower. They share a shape: rotates by a small set of
literal distances, written plainly enough that LLVM already recognised the idiom
and emitted a single machine rotate. Routing those through an intrinsic can only
add work.

| | 32-bit | 64-bit |
| --- | ---: | ---: |
| `sha1` | 1.02x | **0.89x** |
| `poly1305` | 1.02x | 0.95x |
| `tea` | 0.96x | 0.99x |
| `argon2id` | 1.01x | 0.98x |
| `ascon-aead-dec` | 0.97x | 1.02x |

`sha1` is the clearest case: three rotate distances, 1, 5 and 30, all
constant. It is worth reverting that module to the shift-pair form if SHA-1
throughput matters to you.

## Caveat

Throughput measurements, not verified results. The vector runner does not run
under the LLVM backend, so none of these binaries has been checked against the
test suite. The same sources pass all 4375 vectors under both VB6 projects,
which exercises the `#Else` paths rather than the `HasOperators` paths these
binaries compile.


---

📡 daily picks: [https://194-242-56-10.sslip.io/m/gh](https://194-242-56-10.sslip.io/m/gh)
