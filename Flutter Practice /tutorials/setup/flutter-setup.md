---
title: "Flutter Setup"
date: "2024-12-19T10:30:00Z"
tags: ["flutter", "setup"]
source: "Cursor"
---

# Flutter SDK Installation on Windows

## Prerequisites

Before installing Flutter, ensure you have these tools installed:

### 1. Git for Windows
- Download from: https://git-scm.com/download/win
- Install with default settings
- Verify installation: Open Command Prompt and run `git --version`

### 2. Visual Studio Code (Recommended)
- Download from: https://code.visualstudio.com/
- Install Flutter and Dart extensions after installation

## Flutter SDK Installation

### Method 1: Direct Download (Recommended)

1. **Download Flutter SDK**
   - Go to: https://docs.flutter.dev/get-started/install/windows
   - Click "Download Flutter SDK"
   - Extract the zip file to `C:\flutter` (avoid spaces in path)

2. **Add Flutter to PATH**
   - Open System Properties → Environment Variables
   - Under "System Variables", find and select "Path"
   - Click "Edit" → "New"
   - Add: `C:\flutter\bin`
   - Click "OK" to save

3. **Verify Installation**
   - Open Command Prompt (cmd) or PowerShell
   - Run: `flutter --version`
   - You should see Flutter version information

### Method 2: Using Git (For Developers)

```bash
# Clone Flutter repository
git clone https://github.com/flutter/flutter.git -b stable C:\flutter

# Add to PATH (same as Method 1)
# Add C:\flutter\bin to your system PATH
```

## Post-Installation Setup

### 1. Run Flutter Doctor
```bash
flutter doctor
```

This command checks your environment and shows what needs to be configured.

### 2. Install Android Studio (For Android Development)

1. Download from: https://developer.android.com/studio
2. Install with default settings
3. During installation, make sure to install:
   - Android SDK
   - Android SDK Platform-Tools
   - Android Virtual Device

### 3. Accept Android Licenses
```bash
flutter doctor --android-licenses
```

### 4. Install Visual Studio (For Windows Development)

- Download Visual Studio Community (free)
- During installation, select "Desktop development with C++" workload
- This enables Windows app development

## IDE Setup

### Visual Studio Code Extensions
Install these essential extensions:
- Flutter
- Dart
- Flutter Intl
- Bracket Pair Colorizer

### Android Studio Setup
1. Open Android Studio
2. Go to File → Settings → Plugins
3. Install "Flutter" plugin (Dart plugin installs automatically)
4. Restart Android Studio

## Verify Complete Setup

Run this command to check everything:
```bash
flutter doctor -v
```

All checkmarks should be green for a complete setup.

## Common Issues & Solutions

### Issue: "flutter is not recognized"
**Solution**: Restart your terminal/command prompt after adding Flutter to PATH

### Issue: Android licenses not accepted
**Solution**: Run `flutter doctor --android-licenses` and accept all licenses

### Issue: No connected devices
**Solution**: 
- For Android: Start an emulator or connect a physical device
- For Windows: Run `flutter config --enable-windows-desktop`

## Next Steps

1. Create your first Flutter project:
   ```bash
   flutter create my_first_app
   cd my_first_app
   flutter run
   ```

2. Choose your target platform:
   - Android: `flutter run` (with emulator/device connected)
   - Windows: `flutter run -d windows`
   - Web: `flutter run -d chrome`

## Useful Commands

```bash
# Check Flutter version
flutter --version

# Check for updates
flutter upgrade

# List available devices
flutter devices

# Create new project
flutter create project_name

# Run on specific device
flutter run -d device_id

# Build for release
flutter build apk          # Android
flutter build windows      # Windows
flutter build web          # Web
```

## System Requirements

- **OS**: Windows 10 or later (64-bit)
- **RAM**: 8GB minimum, 16GB recommended
- **Disk Space**: 2.8GB for Flutter + dependencies
- **Tools**: Git, Visual Studio Code, Android Studio (for Android development)
