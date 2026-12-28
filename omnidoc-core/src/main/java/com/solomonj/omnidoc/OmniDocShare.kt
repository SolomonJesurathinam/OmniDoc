package com.solomonj.omnidoc

import android.content.ClipData
import android.content.ContentValues
import android.content.Context
import android.content.Intent
import android.graphics.Bitmap
import android.net.Uri
import android.os.Build
import android.os.Environment
import android.os.Handler
import android.os.Looper
import android.provider.MediaStore
import android.webkit.MimeTypeMap
import android.widget.Toast
import androidx.annotation.RequiresApi
import androidx.core.content.FileProvider
import java.io.File
import java.io.OutputStream
import java.util.concurrent.Executors

/** The engine's own, so that it never meets another FileProvider in the app it is part of. */
class OmniDocFileProvider : FileProvider()

/** Gives an open document to another app. */
object OmniDocShare {
    private val worker = Executors.newSingleThreadExecutor()

    @JvmStatic
    fun share(context: Context, source: OmniDocSource) = give(context, source) { uri, type ->
        Intent(Intent.ACTION_SEND).setType(type).putExtra(Intent.EXTRA_STREAM, uri)
    }

    @JvmStatic
    fun openElsewhere(context: Context, source: OmniDocSource) = give(context, source) { uri, type ->
        Intent(Intent.ACTION_VIEW).setDataAndType(uri, type)
    }

    /** Gives a picture made of a page to another app. */
    @JvmStatic
    fun sharePicture(context: Context, picture: Bitmap, name: String) = hand(context, name, "image/png", {
        copyOf(context.applicationContext, name) { out -> picture.compress(Bitmap.CompressFormat.PNG, 100, out) }
    }) { uri, type -> Intent(Intent.ACTION_SEND).setType(type).putExtra(Intent.EXTRA_STREAM, uri) }

    /** Whether [savePicture] can be used: before Android 10 it would take a permission, and a picture is only shared. */
    @JvmStatic
    val canSavePicture: Boolean get() = Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q

    /** Puts a picture among the phone's own, and says so. */
    @RequiresApi(Build.VERSION_CODES.Q)
    @JvmStatic
    fun savePicture(context: Context, picture: Bitmap, name: String) {
        val app = context.applicationContext
        worker.execute {
            val saved = runCatching {
                val all = MediaStore.Images.Media.getContentUri(MediaStore.VOLUME_EXTERNAL_PRIMARY)
                val values = ContentValues().apply {
                    put(MediaStore.MediaColumns.DISPLAY_NAME, safe(name))
                    put(MediaStore.MediaColumns.MIME_TYPE, "image/png")
                    put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_PICTURES)
                    put(MediaStore.MediaColumns.IS_PENDING, 1)
                }
                val uri = app.contentResolver.insert(all, values)!!
                app.contentResolver.openOutputStream(uri)!!.use { picture.compress(Bitmap.CompressFormat.PNG, 100, it) }
                app.contentResolver.update(uri, ContentValues().apply { put(MediaStore.MediaColumns.IS_PENDING, 0) }, null, null)
            }.isSuccess
            Handler(Looper.getMainLooper()).post { Toast.makeText(app, if (saved) R.string.omnidoc_picture_saved else R.string.omnidoc_picture_failed, Toast.LENGTH_LONG).show() }
        }
    }

    private fun give(context: Context, source: OmniDocSource, intent: (Uri, String) -> Intent) {
        val app = context.applicationContext
        val name = source.displayName(app)
        hand(context, name, typeOf(name), { readable(app, source, name) }, intent)
    }

    private fun hand(context: Context, name: String, type: String, make: () -> Uri, intent: (Uri, String) -> Intent) {
        val app = context.applicationContext
        worker.execute {
            val uri = runCatching(make).getOrNull()
            Handler(Looper.getMainLooper()).post {
                if (uri == null) {
                    Toast.makeText(app, R.string.omnidoc_share_failed, Toast.LENGTH_LONG).show()
                    return@post
                }
                val send = intent(uri, type).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                send.clipData = ClipData.newUri(app.contentResolver, name, uri)
                val chooser = Intent.createChooser(send, null).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                if (context !is android.app.Activity) chooser.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
                runCatching { context.startActivity(chooser) }.onFailure { Toast.makeText(app, R.string.omnidoc_no_app, Toast.LENGTH_LONG).show() }
            }
        }
    }

    /** An address another app may read the document at: a copy of it, since a file or a link given to this app is often this app's alone. */
    private fun readable(app: Context, source: OmniDocSource, name: String): Uri =
        copyOf(app, name) { out -> source.openStream(app)!!.use { from -> from.copyTo(out) } }

    private fun safe(name: String) = name.replace(Regex("[\\\\/:*?\"<>|\\u0000-\\u001f]"), "_").trim('.', ' ').ifEmpty { "document" }

    private fun copyOf(app: Context, name: String, write: (OutputStream) -> Unit): Uri {
        val folder = File(app.cacheDir, "omnidoc_shared")
        folder.deleteRecursively()
        folder.mkdirs()
        val copy = File(folder, safe(name))
        copy.outputStream().use(write)
        return FileProvider.getUriForFile(app, "${app.packageName}.omnidoc.files", copy)
    }

    private fun typeOf(name: String): String {
        val ext = OmniDocFormat.extractExtension(name)
        return MimeTypeMap.getSingleton().getMimeTypeFromExtension(ext) ?: "application/octet-stream"
    }
}
