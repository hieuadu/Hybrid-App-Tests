#!/usr/bin/env bash
set -euxo pipefail
# All inputs are retained verbatim in corresponding-source.zip.
ROOT="$PWD/ffmpeg-build"; SRC="$ROOT/sources"; WORK="$ROOT/work"; PREFIX="$ROOT/prefix"
mkdir -p "$SRC" "$WORK" "$PREFIX" "$ROOT/bin"
NPROC=$(nproc); CROSS=x86_64-w64-mingw32
export PKG_CONFIG_LIBDIR="$PREFIX/lib/pkgconfig:$PREFIX/share/pkgconfig"; export PKG_CONFIG_PATH="$PKG_CONFIG_LIBDIR"
# Fetch and capture the exact distributed source inputs.
curl -fL --retry 3 https://ffmpeg.org/releases/ffmpeg-7.1.6.tar.xz -o "$SRC/ffmpeg.tar.xz"
curl -fL --retry 3 https://github.com/madler/zlib/archive/refs/tags/v1.3.1.tar.gz -o "$SRC/zlib.tar.gz"
curl -fL --retry 3 https://github.com/freetype/freetype/archive/refs/tags/VER-2-13-3.tar.gz -o "$SRC/freetype.tar.gz"
curl -fL --retry 3 https://github.com/harfbuzz/harfbuzz/archive/refs/tags/10.4.0.tar.gz -o "$SRC/harfbuzz.tar.gz"
curl -fL --retry 3 https://github.com/webmproject/libvpx/archive/refs/tags/v1.15.2.tar.gz -o "$SRC/libvpx.tar.gz"
git clone --depth=1 --branch stable https://code.videolan.org/videolan/x264.git "$WORK/x264"
git -C "$WORK/x264" rev-parse HEAD > "$SRC/x264-revision.txt"
git -C "$WORK/x264" archive --format=tar.gz --prefix=x264/ HEAD > "$SRC/x264.tar.gz"
for lib in ffmpeg zlib freetype harfbuzz libvpx; do mkdir "$WORK/$lib"; tar -xf "$SRC/$lib".tar.* -C "$WORK/$lib" --strip-components=1; done
cd "$WORK/zlib"
cmake -S . -B b -DCMAKE_SYSTEM_NAME=Windows -DCMAKE_C_COMPILER=$CROSS-gcc -DCMAKE_INSTALL_PREFIX="$PREFIX" -DZLIB_BUILD_EXAMPLES=OFF
cmake --build b -j"$NPROC"; cmake --install b
rm -f "$PREFIX"/lib/*.dll.a
cp "$PREFIX/lib/libzlibstatic.a" "$PREFIX/lib/libz.a"
cd "$WORK/freetype"
cmake -S . -B b -DCMAKE_SYSTEM_NAME=Windows -DCMAKE_C_COMPILER=$CROSS-gcc -DCMAKE_INSTALL_PREFIX="$PREFIX" -DCMAKE_PREFIX_PATH="$PREFIX" -DBUILD_SHARED_LIBS=OFF -DFT_DISABLE_HARFBUZZ=ON -DFT_DISABLE_BZIP2=ON -DFT_DISABLE_PNG=ON -DFT_DISABLE_BROTLI=ON -DFT_DISABLE_ZLIB=ON
cmake --build b -j"$NPROC"; cmake --install b
cd "$WORK/harfbuzz"
cmake -S . -B b -DCMAKE_SYSTEM_NAME=Windows -DCMAKE_C_COMPILER=$CROSS-gcc -DCMAKE_CXX_COMPILER=$CROSS-g++ -DCMAKE_CXX_FLAGS="-Wa,-mbig-obj" -DCMAKE_BUILD_TYPE=Release -DCMAKE_INSTALL_PREFIX="$PREFIX" -DCMAKE_PREFIX_PATH="$PREFIX" -DBUILD_SHARED_LIBS=OFF -DHB_BUILD_UTILS=OFF -DHB_BUILD_TESTS=OFF -DHB_BUILD_SUBSET=OFF -DHB_HAVE_FREETYPE=ON -DHB_HAVE_GLIB=OFF -DHB_HAVE_ICU=OFF -DHB_HAVE_GRAPHITE2=OFF
cmake --build b -j"$NPROC"; cmake --install b
cd "$WORK/x264"
./configure --host=$CROSS --cross-prefix=$CROSS- --prefix="$PREFIX" --enable-static --disable-cli --disable-opencl
make -j"$NPROC"; make install
cd "$WORK/libvpx"
CROSS=$CROSS- ./configure --target=x86_64-win64-gcc --prefix="$PREFIX" --disable-examples --disable-tools --disable-docs --disable-unit-tests --disable-shared --enable-static --enable-vp8 --enable-vp9
make -j"$NPROC"; make install
cd "$WORK/ffmpeg"
# Show exact linker diagnostics if configure fails.
trap 'tail -100 ffbuild/config.log || true' ERR
for pkg in zlib freetype2 harfbuzz x264 vpx; do pkg-config --static --cflags --libs "$pkg"; done
./configure --prefix="$PREFIX" --arch=x86_64 --target-os=mingw32 --cross-prefix=$CROSS- --enable-cross-compile --enable-static --disable-shared --disable-autodetect --disable-doc --disable-debug --disable-ffplay --disable-network --disable-everything --enable-avdevice --enable-indev=lavfi --enable-gpl --enable-libx264 --enable-libvpx --enable-libfreetype --enable-libharfbuzz --enable-zlib --enable-swscale --enable-swresample --enable-avfilter --enable-avformat --enable-avcodec --enable-ffmpeg --enable-ffprobe --enable-protocol=file,pipe --enable-demuxer=mov,matroska,avi,image2,rawvideo --enable-muxer=mp4,mov,webm,matroska,avi,image2,rawvideo,null --enable-decoder=wrapped_avframe,h264,hevc,vp8,vp9,av1,mpeg4,mpeg2video,mpeg1video,mjpeg,prores,rawvideo,png,ffv1,huffyuv,dvvideo,msmpeg4v1,msmpeg4v2,msmpeg4v3,wmv1,wmv2,wmv3,theora,vc1 --enable-encoder=wrapped_avframe,libx264,libvpx_vp8,libvpx_vp9,png,mpeg4,rawvideo --enable-parser=h264,hevc,vp8,vp9,av1,mpeg4video,mpegvideo,mjpeg --enable-filter=settb,setpts,setsar,format,pad,drawtext,xstack,scale,select,fps,buffer,buffersink,null,trim,color,testsrc2,drawbox,transpose,hflip,vflip,rotate --enable-bsf=h264_mp4toannexb,hevc_mp4toannexb,vp9_superframe,extract_extradata --pkg-config=pkg-config --pkg-config-flags=--static --extra-cflags="-I$PREFIX/include" --extra-ldflags="-L$PREFIX/lib -static -static-libgcc -static-libstdc++" --extra-libs="-lstdc++ -lwinpthread -lgdi32 -luser32"
make -j"$NPROC" ffmpeg.exe ffprobe.exe
$CROSS-strip ffmpeg.exe ffprobe.exe
cp ffmpeg.exe ffprobe.exe "$ROOT/bin/"
cp COPYING.GPLv2 "$ROOT/bin/COPYING.GPLv2"
cp COPYING.LGPLv2.1 "$ROOT/bin/COPYING.LGPLv2.1"
cp config.h config.log "$SRC/" 2>/dev/null || cp config.h ffbuild/config.log "$SRC/"
cp "$ROOT/../VideoCompare/packaging/build-ffmpeg-win64.sh" "$SRC/"
(cd "$SRC"; sha256sum *.tar.* > SHA256SUMS.txt; zip -q -r "$ROOT/corresponding-source.zip" .)
