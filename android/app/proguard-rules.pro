# Keep JavascriptInterface bridge methods
-keepclassmembers class com.kantorku.office.OfficeBridge {
    @android.webkit.JavascriptInterface <methods>;
}
