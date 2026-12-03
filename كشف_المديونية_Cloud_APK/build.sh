#!/bin/bash
# بناء APK بدون Gradle: javac -> d8 -> aapt2 -> zipalign -> apksigner
set -euo pipefail
cd "$(dirname "$0")"
SDK=/root/.buildozer/android/platform/android-sdk
BT=$SDK/build-tools/37.0.0
JAR=$SDK/platforms/android-33/android.jar
JAVAC=/usr/lib/jvm/java-17-openjdk-amd64/bin/javac
VERSION_NAME=${VERSION_NAME:-1.0.0}
VERSION_CODE=${VERSION_CODE:-1}

rm -rf build && mkdir -p build/classes build/dex build/res
$JAVAC -source 8 -target 8 -bootclasspath "$JAR" -encoding UTF-8 -nowarn \
  -d build/classes src/com/kanz/kashf/MainActivity.java 2>&1 | grep -v "warning: \[options\]" || true
$BT/d8 --lib "$JAR" --min-api 24 --release --output build/dex $(find build/classes -name '*.class')
$BT/aapt2 compile --dir res -o build/res/res.zip
$BT/aapt2 link -o build/unsigned.apk -I "$JAR" --manifest AndroidManifest.xml -A assets \
  --min-sdk-version 24 --target-sdk-version 33 \
  --version-code "$VERSION_CODE" --version-name "$VERSION_NAME" build/res/res.zip
(cd build/dex && zip -q ../unsigned.apk classes.dex)
$BT/zipalign -f -p 4 build/unsigned.apk build/aligned.apk

KS=signing/kashf-release.jks
if [ ! -f "$KS" ]; then
  mkdir -p signing
  PASS=$(head -c 18 /dev/urandom | base64 | tr -dc 'A-Za-z0-9' | head -c 20)
  echo "$PASS" > signing/keystore-password.txt
  keytool -genkeypair -keystore "$KS" -storepass "$PASS" -keypass "$PASS" -alias kashf \
    -keyalg RSA -keysize 2048 -validity 10000 -dname "CN=Kashf Debt App, O=KANZ" 2>&1 | grep -v Picked || true
fi
PASS=$(cat signing/keystore-password.txt)
$BT/apksigner sign --ks "$KS" --ks-pass "pass:$PASS" --key-pass "pass:$PASS" \
  --out "build/kashf-$VERSION_NAME.apk" build/aligned.apk
$BT/apksigner verify --print-certs "build/kashf-$VERSION_NAME.apk" | head -3
echo "APK: build/kashf-$VERSION_NAME.apk"
