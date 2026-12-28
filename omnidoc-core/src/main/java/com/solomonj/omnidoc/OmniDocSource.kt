package com.solomonj.omnidoc

import android.content.Context
import android.net.Uri
import android.provider.OpenableColumns
import java.io.File
import java.io.FileInputStream
import java.io.InputStream
import java.nio.ByteBuffer
import java.nio.charset.CodingErrorAction

/**
 * Where a document comes from: a file of the app's own, or a `content://` link such as
 * the phone's file picker or another app hands over.
 */
sealed class OmniDocSource {

    abstract fun displayName(context: Context): String
    abstract fun contentLength(context: Context): Long
    abstract fun openStream(context: Context): InputStream?

    data class FromFile(val file: File) : OmniDocSource() {
        override fun displayName(context: Context): String = file.name
        override fun contentLength(context: Context): Long = if (file.exists()) file.length() else -1L
        override fun openStream(context: Context): InputStream? =
            if (file.exists() && file.canRead()) FileInputStream(file) else null
    }

    data class FromUri(
        val uri: Uri,
        val explicitFileName: String? = null
    ) : OmniDocSource() {
        override fun displayName(context: Context): String {
            if (!explicitFileName.isNullOrBlank()) return explicitFileName
            if (uri.scheme == "file") {
                uri.path?.let { return File(it).name }
            }
            return try {
                context.contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { cursor ->
                    if (cursor.moveToFirst()) {
                        val idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME)
                        if (idx >= 0) cursor.getString(idx) else null
                    } else null
                } ?: uri.lastPathSegment?.substringAfterLast('/') ?: "document"
            } catch (_: Exception) {
                uri.lastPathSegment?.substringAfterLast('/') ?: "document"
            }
        }

        override fun contentLength(context: Context): Long {
            if (uri.scheme == "file") {
                val f = uri.path?.let { File(it) }
                return if (f != null && f.exists()) f.length() else -1L
            }
            return try {
                context.contentResolver.openAssetFileDescriptor(uri, "r")?.use { afd ->
                    afd.length
                } ?: -1L
            } catch (_: Exception) {
                -1L
            }
        }

        override fun openStream(context: Context): InputStream? {
            return try {
                if (uri.scheme == "file") {
                    uri.path?.let { FileInputStream(File(it)) }
                } else {
                    context.contentResolver.openInputStream(uri)
                }
            } catch (_: Exception) {
                null
            }
        }
    }

    fun readHeaderBytes(context: Context, maxBytes: Int = 64): ByteArray? {
        return try {
            openStream(context)?.use { stream ->
                val buf = ByteArray(maxBytes)
                var total = 0
                while (total < maxBytes) {
                    val r = stream.read(buf, total, maxBytes - total)
                    if (r <= 0) break
                    total += r
                }
                if (total <= 0) null else if (total == maxBytes) buf else buf.copyOf(total)
            }
        } catch (_: Exception) {
            null
        }
    }

    /**
     * Lightweight encoding sniff matching `X-OmniDoc-Encoding` for plain-text & CSV files without BOM.
     */
    fun guessTextEncoding(context: Context): String? {
        val sample = readHeaderBytes(context, 4096) ?: return null
        if (sample.size >= 2) {
            val b0 = sample[0].toInt() and 0xFF
            val b1 = sample[1].toInt() and 0xFF
            if ((b0 == 0xFF && b1 == 0xFE) || (b0 == 0xFE && b1 == 0xFF)) return null // BOM present
        }
        if (sample.size >= 3 &&
            (sample[0].toInt() and 0xFF) == 0xEF &&
            (sample[1].toInt() and 0xFF) == 0xBB &&
            (sample[2].toInt() and 0xFF) == 0xBF
        ) return null

        return try {
            val decoder = Charsets.UTF_8.newDecoder()
                .onMalformedInput(CodingErrorAction.REPORT)
                .onUnmappableCharacter(CodingErrorAction.REPORT)
            decoder.decode(ByteBuffer.wrap(sample))
            "utf-8"
        } catch (_: Exception) {
            "windows-1252"
        }
    }

    companion object {
        @JvmStatic
        fun fromFile(file: File): OmniDocSource = FromFile(file)

        @JvmStatic
        @JvmOverloads
        fun fromUri(uri: Uri, fileName: String? = null): OmniDocSource = FromUri(uri, fileName)
    }
}
