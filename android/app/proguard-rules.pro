# Keep WebView JS interfaces and AndroidX WebKit classes
-keepattributes *Annotation*
-keepclassmembers class * {
    @android.webkit.JavascriptInterface <methods>;
}
