[app]
title = كشف المديونية
package.name = kashf
package.domain = org.debt
source.dir = .
source.include_exts = py,ttf,png,jpg,kv,json
version = 1.0.0
requirements = python3,kivy,openpyxl,et_xmlfile,pdfminer.six,charset-normalizer,arabic-reshaper,python-bidi
orientation = portrait
fullscreen = 0
android.permissions = READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE
android.api = 33
android.minapi = 24
android.ndk = 25b
android.archs = arm64-v8a, armeabi-v7a
android.accept_sdk_license = True
p4a.source_dir = /root/p4a-src
p4a.bootstrap = sdl2
android.allow_backup = True
log_level = 2
warn_on_root = 0

[buildozer]
log_level = 2
warn_on_root = 0
