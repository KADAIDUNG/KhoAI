package com.ddcvt.khoai;

import android.Manifest;
import android.annotation.SuppressLint;
import android.app.Activity;
import android.app.DownloadManager;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.graphics.Bitmap;
import android.graphics.Color;
import android.graphics.Typeface;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
import android.view.WindowManager;
import android.webkit.CookieManager;
import android.webkit.DownloadListener;
import android.webkit.JavascriptInterface;
import android.webkit.PermissionRequest;
import android.webkit.URLUtil;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Button;
import android.widget.FrameLayout;
import android.widget.LinearLayout;
import android.widget.ProgressBar;
import android.widget.TextView;
import android.widget.Toast;

import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStream;

public class MainActivity extends Activity {

    private static final String APP_URL = "https://khoai-mobile.onrender.com/";
    private static final int DARK_SLATE = 0xFF0F172A;
    private static final int CARD_BG = 0xFF1E293B;
    private static final int ACCENT_BLUE = 0xFF2563EB;
    private static final int REQ_FILE_CHOOSER = 1001;
    private static final int REQ_AUDIO_PERMISSION = 1002;

    private WebView webView;
    private LinearLayout loadingOverlay;
    private LinearLayout errorOverlay;
    private TextView errorDetailText;

    private ValueCallback<Uri[]> pendingFileCallback;
    private PermissionRequest pendingWebPermission;
    private boolean pageLoadedSuccessfully = false;

    @SuppressLint("SetJavaScriptEnabled")
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);

        Window window = getWindow();
        if (window != null) {
            window.addFlags(WindowManager.LayoutParams.FLAG_DRAWS_SYSTEM_BAR_BACKGROUNDS);
            window.setStatusBarColor(DARK_SLATE);
            window.setNavigationBarColor(DARK_SLATE);
        }

        FrameLayout root = new FrameLayout(this);
        root.setBackgroundColor(DARK_SLATE);
        root.setLayoutParams(new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
        ));

        webView = new WebView(this);
        webView.setBackgroundColor(DARK_SLATE);
        webView.setLayoutParams(new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
        ));
        configureWebView(webView);
        root.addView(webView);

        loadingOverlay = buildLoadingOverlay();
        root.addView(loadingOverlay);

        errorOverlay = buildErrorOverlay();
        errorOverlay.setVisibility(View.GONE);
        root.addView(errorOverlay);

        setContentView(root);

        if (savedInstanceState != null) {
            webView.restoreState(savedInstanceState);
        } else {
            webView.loadUrl(APP_URL);
        }
    }

    @SuppressLint("SetJavaScriptEnabled")
    private void configureWebView(WebView view) {
        WebSettings settings = view.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(true);
        settings.setDatabaseEnabled(true);
        settings.setAllowFileAccess(true);
        settings.setAllowContentAccess(true);
        settings.setMediaPlaybackRequiresUserGesture(false);
        settings.setSupportMultipleWindows(false);
        settings.setJavaScriptCanOpenWindowsAutomatically(true);
        settings.setUseWideViewPort(true);
        settings.setLoadWithOverviewMode(true);
        settings.setBuiltInZoomControls(false);
        settings.setDisplayZoomControls(false);
        settings.setCacheMode(WebSettings.LOAD_DEFAULT);
        settings.setMixedContentMode(WebSettings.MIXED_CONTENT_COMPATIBILITY_MODE);

        CookieManager cookieManager = CookieManager.getInstance();
        cookieManager.setAcceptCookie(true);
        cookieManager.setAcceptThirdPartyCookies(view, true);

        view.addJavascriptInterface(new AndroidDownloadBridge(), "KhoAIAndroid");

        view.setWebViewClient(new WebViewClient() {
            @Override
            public void onPageStarted(WebView v, String url, Bitmap favicon) {
                super.onPageStarted(v, url, favicon);
                errorOverlay.setVisibility(View.GONE);
                if (!pageLoadedSuccessfully) {
                    loadingOverlay.setVisibility(View.VISIBLE);
                }
            }

            @Override
            public void onPageFinished(WebView v, String url) {
                super.onPageFinished(v, url);
                pageLoadedSuccessfully = true;
                loadingOverlay.setVisibility(View.GONE);
                injectBlobDownloadHook(v);
            }

            @Override
            public void onReceivedError(WebView v, WebResourceRequest request, WebResourceError error) {
                super.onReceivedError(v, request, error);
                if (request != null && request.isForMainFrame()) {
                    loadingOverlay.setVisibility(View.GONE);
                    String desc = (error != null && error.getDescription() != null)
                            ? error.getDescription().toString()
                            : "Không có kết nối mạng";
                    if (errorDetailText != null) {
                        errorDetailText.setText("Không thể kết nối máy chủ KhoAI.\n(" + desc + ")");
                    }
                    errorOverlay.setVisibility(View.VISIBLE);
                }
            }
        });

        view.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(
                    WebView webView,
                    ValueCallback<Uri[]> filePathCallback,
                    FileChooserParams fileChooserParams
            ) {
                if (pendingFileCallback != null) {
                    pendingFileCallback.onReceiveValue(null);
                    pendingFileCallback = null;
                }
                pendingFileCallback = filePathCallback;

                Intent intent = new Intent(Intent.ACTION_GET_CONTENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("*/*");
                intent.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, false);

                try {
                    startActivityForResult(
                            Intent.createChooser(intent, "Chọn tệp tải lên KhoAI"),
                            REQ_FILE_CHOOSER
                    );
                    return true;
                } catch (Exception e) {
                    if (pendingFileCallback != null) {
                        pendingFileCallback.onReceiveValue(null);
                        pendingFileCallback = null;
                    }
                    Toast.makeText(MainActivity.this, "Không thể mở trình chọn tệp", Toast.LENGTH_SHORT).show();
                    return false;
                }
            }

            @Override
            public void onPermissionRequest(final PermissionRequest request) {
                if (request == null) {
                    return;
                }
                runOnUiThread(() -> {
                    String[] resources = request.getResources();
                    boolean wantsAudio = false;
                    if (resources != null) {
                        for (String r : resources) {
                            if (PermissionRequest.RESOURCE_AUDIO_CAPTURE.equals(r)) {
                                wantsAudio = true;
                                break;
                            }
                        }
                    }
                    if (!wantsAudio) {
                        request.deny();
                        return;
                    }
                    if (checkSelfPermission(Manifest.permission.RECORD_AUDIO) == PackageManager.PERMISSION_GRANTED) {
                        request.grant(new String[]{PermissionRequest.RESOURCE_AUDIO_CAPTURE});
                    } else {
                        if (pendingWebPermission != null) {
                            pendingWebPermission.deny();
                        }
                        pendingWebPermission = request;
                        requestPermissions(new String[]{Manifest.permission.RECORD_AUDIO}, REQ_AUDIO_PERMISSION);
                    }
                });
            }
        });

        view.setDownloadListener(new DownloadListener() {
            @Override
            public void onDownloadStart(
                    String url,
                    String userAgent,
                    String contentDisposition,
                    String mimeType,
                    long contentLength
            ) {
                if (url == null || url.startsWith("blob:") || url.startsWith("data:")) {
                    return;
                }
                try {
                    String filename = URLUtil.guessFileName(url, contentDisposition, mimeType);
                    if (filename == null || filename.trim().isEmpty()) {
                        filename = "KhoAI_Download_" + System.currentTimeMillis();
                    }
                    DownloadManager.Request dmReq = new DownloadManager.Request(Uri.parse(url));
                    if (mimeType != null && !mimeType.isEmpty()) {
                        dmReq.setMimeType(mimeType);
                    }
                    String cookies = CookieManager.getInstance().getCookie(url);
                    if (cookies != null && !cookies.isEmpty()) {
                        dmReq.addRequestHeader("Cookie", cookies);
                    }
                    if (userAgent != null && !userAgent.isEmpty()) {
                        dmReq.addRequestHeader("User-Agent", userAgent);
                    }
                    dmReq.setTitle(filename);
                    dmReq.setDescription("Đang tải từ KhoAI...");
                    dmReq.setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
                    dmReq.setDestinationInExternalPublicDir(Environment.DIRECTORY_DOWNLOADS, filename);

                    DownloadManager dm = (DownloadManager) getSystemService(DOWNLOAD_SERVICE);
                    if (dm != null) {
                        dm.enqueue(dmReq);
                        Toast.makeText(MainActivity.this, "Đang tải xuống Downloads: " + filename, Toast.LENGTH_SHORT).show();
                    }
                } catch (Exception e) {
                    Toast.makeText(MainActivity.this, "Lỗi tải tệp: " + e.getMessage(), Toast.LENGTH_SHORT).show();
                }
            }
        });
    }

    private void injectBlobDownloadHook(WebView view) {
        String js = "(function(){"
                + "if(window.__khoaiBlobHooked) return;"
                + "window.__khoaiBlobHooked = true;"
                + "function handleBlobLink(el){"
                + "  var fname = el.getAttribute('download') || 'Bao_Cao_KhoAI.xlsx';"
                + "  fetch(el.href).then(function(r){ return r.blob(); }).then(function(blob){"
                + "    var reader = new FileReader();"
                + "    reader.onloadend = function(){"
                + "      if(window.KhoAIAndroid && reader.result){"
                + "        window.KhoAIAndroid.saveBase64(String(reader.result), fname, blob.type || 'application/octet-stream');"
                + "      }"
                + "    };"
                + "    reader.readAsDataURL(blob);"
                + "  }).catch(function(err){ console.error('KhoAI blob download error', err); });"
                + "}"
                + "var origClick = HTMLAnchorElement.prototype.click;"
                + "HTMLAnchorElement.prototype.click = function(){"
                + "  if(this.href && this.href.indexOf('blob:') === 0){ handleBlobLink(this); return; }"
                + "  return origClick.apply(this, arguments);"
                + "};"
                + "document.addEventListener('click', function(ev){"
                + "  var el = ev.target;"
                + "  while(el && el.tagName !== 'A'){ el = el.parentElement; }"
                + "  if(!el || !el.href || el.href.indexOf('blob:') !== 0) return;"
                + "  ev.preventDefault();"
                + "  handleBlobLink(el);"
                + "}, true);"
                + "})();";
        view.evaluateJavascript(js, null);
    }

    private LinearLayout buildLoadingOverlay() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER);
        box.setBackgroundColor(DARK_SLATE);
        box.setLayoutParams(new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
        ));

        ProgressBar spinner = new ProgressBar(this);
        spinner.setIndeterminate(true);
        LinearLayout.LayoutParams spLp = new LinearLayout.LayoutParams(dp(48), dp(48));
        spLp.bottomMargin = dp(16);
        box.addView(spinner, spLp);

        TextView label = new TextView(this);
        label.setText("Đang kết nối KhoAI...");
        label.setTextColor(Color.WHITE);
        label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
        label.setTypeface(Typeface.DEFAULT_BOLD);
        label.setGravity(Gravity.CENTER);
        box.addView(label);

        return box;
    }

    private LinearLayout buildErrorOverlay() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER);
        box.setBackgroundColor(DARK_SLATE);
        int pad = dp(28);
        box.setPadding(pad, pad, pad, pad);
        box.setLayoutParams(new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
        ));

        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        card.setGravity(Gravity.CENTER);
        card.setBackgroundColor(CARD_BG);
        int cPad = dp(24);
        card.setPadding(cPad, cPad, cPad, cPad);
        box.addView(card, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT
        ));

        TextView title = new TextView(this);
        title.setText("Mất kết nối máy chủ KhoAI");
        title.setTextColor(Color.WHITE);
        title.setTextSize(TypedValue.COMPLEX_UNIT_SP, 18);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        title.setGravity(Gravity.CENTER);
        LinearLayout.LayoutParams tLp = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        tLp.bottomMargin = dp(10);
        card.addView(title, tLp);

        errorDetailText = new TextView(this);
        errorDetailText.setText("Vui lòng kiểm tra Wi-Fi / 4G rồi thử tải lại.");
        errorDetailText.setTextColor(0xFFCBD5E1);
        errorDetailText.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        errorDetailText.setGravity(Gravity.CENTER);
        LinearLayout.LayoutParams dLp = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        dLp.bottomMargin = dp(20);
        card.addView(errorDetailText, dLp);

        Button retryBtn = new Button(this);
        retryBtn.setText("Thử kết nối lại");
        retryBtn.setTextColor(Color.WHITE);
        retryBtn.setBackgroundColor(ACCENT_BLUE);
        retryBtn.setPadding(dp(24), dp(12), dp(24), dp(12));
        retryBtn.setOnClickListener(v -> {
            errorOverlay.setVisibility(View.GONE);
            loadingOverlay.setVisibility(View.VISIBLE);
            webView.loadUrl(APP_URL);
        });
        card.addView(retryBtn);

        return box;
    }

    private int dp(int value) {
        return (int) TypedValue.applyDimension(
                TypedValue.COMPLEX_UNIT_DIP,
                value,
                getResources().getDisplayMetrics()
        );
    }

    private class AndroidDownloadBridge {
        @JavascriptInterface
        public void saveBase64(String dataUrl, String filename, String mimeType) {
            if (dataUrl == null || dataUrl.isEmpty()) {
                return;
            }
            String safeName = (filename == null || filename.trim().isEmpty())
                    ? "Bao_Cao_KhoAI.xlsx"
                    : filename.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
            String safeMime = (mimeType == null || mimeType.trim().isEmpty())
                    ? "application/octet-stream"
                    : mimeType.trim();

            try {
                String base64Part = dataUrl;
                int commaIdx = dataUrl.indexOf(',');
                if (commaIdx >= 0) {
                    base64Part = dataUrl.substring(commaIdx + 1);
                }
                byte[] bytes = Base64.decode(base64Part, Base64.DEFAULT);

                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                    ContentValues values = new ContentValues();
                    values.put(MediaStore.MediaColumns.DISPLAY_NAME, safeName);
                    values.put(MediaStore.MediaColumns.MIME_TYPE, safeMime);
                    values.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS);

                    ContentResolver resolver = getContentResolver();
                    Uri uri = resolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
                    if (uri == null) {
                        throw new IllegalStateException("Không tạo được tệp trong Downloads");
                    }
                    try (OutputStream out = resolver.openOutputStream(uri)) {
                        if (out == null) {
                            throw new IllegalStateException("Không mở được luồng ghi tệp");
                        }
                        out.write(bytes);
                        out.flush();
                    }
                } else {
                    @SuppressWarnings("deprecation")
                    File downloadsDir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
                    if (downloadsDir != null && !downloadsDir.exists()) {
                        //noinspection ResultOfMethodCallIgnored
                        downloadsDir.mkdirs();
                    }
                    File outFile = new File(downloadsDir, safeName);
                    try (FileOutputStream fos = new FileOutputStream(outFile)) {
                        fos.write(bytes);
                        fos.flush();
                    }
                }

                final String finalName = safeName;
                runOnUiThread(() ->
                        Toast.makeText(MainActivity.this, "Đã tải xuống Downloads: " + finalName, Toast.LENGTH_LONG).show()
                );
            } catch (Exception e) {
                final String msg = e.getMessage() != null ? e.getMessage() : "Lỗi không xác định";
                runOnUiThread(() ->
                        Toast.makeText(MainActivity.this, "Không thể lưu tệp: " + msg, Toast.LENGTH_LONG).show()
                );
            }
        }
    }

    @Override
    @SuppressWarnings("deprecation")
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode == REQ_FILE_CHOOSER) {
            if (pendingFileCallback != null) {
                Uri[] results = null;
                if (resultCode == RESULT_OK && data != null) {
                    results = WebChromeClient.FileChooserParams.parseResult(resultCode, data);
                    if (results == null && data.getData() != null) {
                        results = new Uri[]{data.getData()};
                    }
                }
                pendingFileCallback.onReceiveValue(results);
                pendingFileCallback = null;
            }
        }
    }

    @Override
    public void onRequestPermissionsResult(int requestCode, String[] permissions, int[] grantResults) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults);
        if (requestCode == REQ_AUDIO_PERMISSION && pendingWebPermission != null) {
            boolean granted = grantResults != null
                    && grantResults.length > 0
                    && grantResults[0] == PackageManager.PERMISSION_GRANTED;
            if (granted) {
                pendingWebPermission.grant(new String[]{PermissionRequest.RESOURCE_AUDIO_CAPTURE});
            } else {
                pendingWebPermission.deny();
                Toast.makeText(this, "Cần cấp quyền Micro để dùng giọng nói", Toast.LENGTH_SHORT).show();
            }
            pendingWebPermission = null;
        }
    }

    @Override
    @SuppressWarnings("deprecation")
    public void onBackPressed() {
        if (webView == null) {
            super.onBackPressed();
            return;
        }
        String closeOverlayJs = "(function(){"
                + "var ids = ['mediaViewerModal', 'miniHistoryDrawer', 'skillPickerPopover'];"
                + "for (var i = 0; i < ids.length; i++) {"
                + "  var el = document.getElementById(ids[i]);"
                + "  if (el && !el.classList.contains('hidden') && el.offsetParent !== null) {"
                + "    var btn = el.querySelector('.close-btn, [data-close], #mediaViewerCloseBtn, #closeMiniHistoryBtn');"
                + "    if (btn) { btn.click(); } else { el.classList.add('hidden'); }"
                + "    return 'closed';"
                + "  }"
                + "}"
                + "return 'none';"
                + "})();";
        webView.evaluateJavascript(closeOverlayJs, value -> {
            if ("\"closed\"".equals(value)) {
                return;
            }
            if (webView.canGoBack()) {
                webView.goBack();
            } else {
                superOnBackPressed();
            }
        });
    }

    @SuppressWarnings("deprecation")
    private void superOnBackPressed() {
        super.onBackPressed();
    }

    @Override
    protected void onSaveInstanceState(Bundle outState) {
        super.onSaveInstanceState(outState);
        if (webView != null) {
            webView.saveState(outState);
        }
    }

    @Override
    protected void onDestroy() {
        if (pendingFileCallback != null) {
            pendingFileCallback.onReceiveValue(null);
            pendingFileCallback = null;
        }
        if (pendingWebPermission != null) {
            pendingWebPermission.deny();
            pendingWebPermission = null;
        }
        if (webView != null) {
            webView.destroy();
            webView = null;
        }
        super.onDestroy();
    }
}
