# This .spec config file tells Buildozer an app's requirements for being built.
# Full Corrected Spec File for Billet Scanner App (2026) - updated for new main.py

[app]

# (str) Title of your application
title = Billet Scanner App

# (str) Package name
package.name = billetscanner

# (str) Package domain (needed for android/ios packaging)
package.domain = org.steelscan

# (str) Source code where the main.py live
source.dir = .

# (list) Source files to include (leave empty to include all the files)
source.include_exts = py,png,jpg,kv,atlas,json

# (str) Application versioning
version = 1.1

# (list) Application requirements
# requests ki jagah app me built-in (urllib) HTTP hai; openpyxl ko et_xmlfile chahiye; plyer = vibration
requirements = python3, kivy, openpyxl, et_xmlfile, plyer, pyjnius, android

# (list) Supported orientations
orientation = portrait

#
# Android specific
#

# (bool) Indicate if the application should be fullscreen or not
fullscreen = 0

# (list) Permissions required for Android 11+ and Zebra Device storage tracking
# VIBRATE = steel dash alarm aane par scanner vibrate kare
android.permissions = android.permission.INTERNET, android.permission.VIBRATE, android.permission.MANAGE_EXTERNAL_STORAGE, android.permission.READ_EXTERNAL_STORAGE, android.permission.WRITE_EXTERNAL_STORAGE

# (int) Target Android API
android.api = 33

# (int) Minimum API your APK will support
android.minapi = 24

# (str) NDK version aur python-for-android ka STABLE release (Python 3.11 + Kivy 2.3.0 ke saath tested combo)
# Naya 'develop' version Python 3.14 use karta hai jisme Kivy 2.3.0 compile nahi hota.
android.ndk = 25b
p4a.branch = v2024.01.21

# (bool) If True, then automatically accept SDK license agreements.
android.accept_sdk_license = True

# (list) The Android archs to build for
android.archs = arm64-v8a, armeabi-v7a

# (bool) enables Android auto backup feature
android.allow_backup = True

[buildozer]

# (int) Log level (0 = error only, 1 = info, 2 = debug)
log_level = 2

# (int) Display warning if buildozer is run as root
warn_on_root = 1
