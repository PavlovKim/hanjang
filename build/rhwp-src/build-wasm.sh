#!/bin/bash
# rhwp 0.9.2(crates.io, MIT) + FraxGen 패치 → ext/media/lib/rhwp/ 를 다시 만든다.
#   필요: ~/.cargo (rustc + wasm32-unknown-unknown), wasm-bindgen-cli 0.2.127, binaryen wasm-opt(개발용)
#   패치만 새 원본에 붙이려면: tar xzf rhwp-0.9.2.crate && cd rhwp-0.9.2 && patch -p1 < ../patches/all.patch
set -e
export PATH=$HOME/.cargo/bin:$PATH
cd "$(dirname "$0")"
( cd rhwp-0.9.2 && cargo build --release --target wasm32-unknown-unknown --lib )
wasm-bindgen --target web --out-name rhwp --out-dir out-rel rhwp-0.9.2/target/wasm32-unknown-unknown/release/rhwp.wasm
~/.local/binaryen/binaryen-version_123/bin/wasm-opt -O2 --enable-bulk-memory --enable-nontrapping-float-to-int --enable-sign-ext --enable-mutable-globals --enable-reference-types --enable-multivalue out-rel/rhwp_bg.wasm -o out-rel/rhwp_bg.opt.wasm
cp out-rel/rhwp.js ../../ext/media/lib/rhwp/rhwp.js
cp out-rel/rhwp_bg.opt.wasm ../../ext/media/lib/rhwp/rhwp_bg.wasm
# rhwp 가 넣어 둔 빈 틀(saved/blank2010.hwp)의 지은이·임시 경로에 rhwp 쪽 개발자 PC 사용자 이름이 있다 → 같은 길이로 지운다
python3 -c "import sys;p=sys.argv[1];b=open(p,'rb').read();open(p,'wb').write(b.replace('cabso'.encode('utf-16le'),'hanja'.encode('utf-16le')))" ../../ext/media/lib/rhwp/rhwp_bg.wasm
echo "설치함: ext/media/lib/rhwp/ (라이선스 ext/media/licenses/rhwp-LICENSE.txt 그대로)"
