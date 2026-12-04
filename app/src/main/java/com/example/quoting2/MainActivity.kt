package com.example.quoting2

import android.annotation.SuppressLint
import android.app.AlertDialog
import android.content.ActivityNotFoundException
import android.content.Context
import android.net.Uri
import android.os.Bundle
import android.print.PrintAttributes
import android.print.PrintManager
import android.webkit.ConsoleMessage
import android.webkit.JavascriptInterface
import android.webkit.ValueCallback
import android.webkit.WebChromeClient
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.Toast
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import android.util.Log
import android.webkit.JsResult
import android.widget.EditText

class MainActivity : AppCompatActivity() {

    private lateinit var webView: WebView
    private var fileCallback: ValueCallback<Array<Uri>>? = null

    private val filePickerLauncher = registerForActivityResult(
        ActivityResultContracts.StartActivityForResult()
    ) { result ->
        val resultData = if (result.resultCode == RESULT_OK) result.data else null
        val results = WebChromeClient.FileChooserParams.parseResult(result.resultCode, resultData)
        fileCallback?.onReceiveValue(results)
        fileCallback = null
    }

    inner class WebAppInterface {
        @JavascriptInterface
        fun printPage() {
            runOnUiThread {
                try {
                    val printManager = getSystemService(PRINT_SERVICE) as PrintManager
                    val jobName = "Deatons_Mechanical_Quote"
                    val printAdapter = webView.createPrintDocumentAdapter(jobName)
                    printManager.print(jobName, printAdapter, PrintAttributes.Builder().build())
                } catch (e: Exception) {
                    Toast.makeText(this@MainActivity, "Failed to print", Toast.LENGTH_SHORT).show()
                }
            }
        }
        
        @JavascriptInterface
        fun showToast(message: String) {
             runOnUiThread {
                  Toast.makeText(this@MainActivity, message, Toast.LENGTH_SHORT).show()
             }
        }

        @JavascriptInterface
        fun showPrompt(message: String, defaultValue: String, callbackId: String) {
            runOnUiThread {
                val input = EditText(this@MainActivity)
                input.setText(defaultValue)
                AlertDialog.Builder(this@MainActivity)
                    .setTitle("Input Required")
                    .setMessage(message)
                    .setView(input)
                    .setPositiveButton("OK") { _, _ ->
                        val result = input.text.toString().replace("\"", "\\\"")
                        webView.evaluateJavascript("if(window['$callbackId']) window['$callbackId'](\"$result\");", null)
                    }
                    .setNegativeButton("Cancel") { dialog, _ ->
                        webView.evaluateJavascript("if(window['$callbackId']) window['$callbackId'](null);", null)
                        dialog.cancel()
                    }
                    .show()
            }
        }

        @JavascriptInterface
        fun showConfirm(message: String, callbackId: String) {
            runOnUiThread {
                AlertDialog.Builder(this@MainActivity)
                    .setMessage(message)
                    .setPositiveButton("Yes") { _, _ ->
                        webView.evaluateJavascript("if(window['$callbackId']) window['$callbackId'](true);", null)
                    }
                    .setNegativeButton("No") { dialog, _ ->
                        webView.evaluateJavascript("if(window['$callbackId']) window['$callbackId'](false);", null)
                        dialog.cancel()
                    }
                    .show()
            }
        }
    }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        supportActionBar?.hide()

        webView = WebView(this)
        
        webView.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            allowFileAccess = true
            allowContentAccess = true
            loadWithOverviewMode = true
            useWideViewPort = true
            builtInZoomControls = true
            displayZoomControls = false
            mixedContentMode = WebSettings.MIXED_CONTENT_ALWAYS_ALLOW
        }

        webView.addJavascriptInterface(WebAppInterface(), "AndroidPrint")
        webView.webViewClient = WebViewClient()
        webView.webChromeClient = object : WebChromeClient() {
            // Intercept javascript alerts to redirect to native toast (if JS bridge fails)
            override fun onJsAlert(
                view: WebView?,
                url: String?,
                message: String?,
                result: JsResult?
            ): Boolean {
                if (message != null) {
                    Toast.makeText(this@MainActivity, message, Toast.LENGTH_SHORT).show()
                }
                result?.confirm()
                return true
            }

            override fun onShowFileChooser(
                webView: WebView?,
                filePathCallback: ValueCallback<Array<Uri>>?,
                fileChooserParams: FileChooserParams?
            ): Boolean {
                fileCallback?.onReceiveValue(null)
                fileCallback = filePathCallback

                val intent = fileChooserParams?.createIntent()
                return try {
                    if (intent != null) {
                        filePickerLauncher.launch(intent)
                        true
                    } else {
                        false
                    }
                } catch (_: ActivityNotFoundException) {
                    fileCallback = null
                    false
                }
            }

            override fun onConsoleMessage(consoleMessage: ConsoleMessage?): Boolean {
                consoleMessage?.apply {
                    Log.d("WebViewConsole", "${message()} -- From line ${lineNumber()} of ${sourceId()}")
                }
                return super.onConsoleMessage(consoleMessage)
            }
        }

        setContentView(webView)

        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() {
                webView.evaluateJavascript("typeof window.handleAndroidBack === 'function' && window.handleAndroidBack();") { result ->
                    val handled = result == "true"
                    if (!handled) {
                        if (webView.canGoBack()) {
                            webView.goBack()
                        } else {
                            isEnabled = false
                            onBackPressedDispatcher.onBackPressed()
                            isEnabled = true
                        }
                    }
                }
            }
        })

        webView.loadUrl("file:///android_asset/Index.html")
    }
}
