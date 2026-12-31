package com.solomonj.omnidoc

import android.content.Context
import android.net.Uri
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import java.io.ByteArrayInputStream
import java.io.FilterInputStream
import java.io.InputStream
import java.util.Locale

/**
 * Zero-socket, zero-Base64 virtual HTTPS origin interceptor (`https://omnidoc.appassets.androidplatform.net`).
 *
 * - Serves bundled viewer HTML/JS/CSS/WOFF2 from `assets/omnidoc/viewer/...` with strict CSP.
 * - Streams the active user document at `/doc/file.<ext>` directly via `InputStream`, or a piece of it at
 *   `?from=<first byte>&to=<the one after the last>`. Not with a Range header: a WebView takes the piece
 *   out of what it is given once more, and any but the first comes out empty.
 */
internal class OmniDocInterceptor(
    private val context: Context,
    private val sourceProvider: () -> OmniDocSource?
) {

    companion object {
        const val VIRTUAL_HOST = "omnidoc.appassets.androidplatform.net"
        const val ORIGIN_URL = "https://$VIRTUAL_HOST"

        private const val STRICT_CSP =
            "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; " +
                "img-src 'self' data: blob:; font-src 'self' data: blob:; media-src 'self' data: blob:; " +
                "connect-src 'self'; worker-src 'self'; frame-src 'none'; object-src 'none'; " +
                "form-action 'none'; base-uri 'none'"

        /** The bytes from [from] up to [to] of a document of [length], or null for the whole. */
        fun pieceAsked(from: String?, to: String?, length: Long): LongRange? {
            val first = from?.toLongOrNull() ?: return null
            val end = minOf(to?.toLongOrNull() ?: return null, length)
            return if (first in 0 until end) first until end else null
        }
    }

    fun intercept(request: WebResourceRequest): WebResourceResponse? {
        val url = request.url ?: return denyResponse(400, "Bad Request")
        if (!url.scheme.equals("https", ignoreCase = true) ||
            !url.host.equals(VIRTUAL_HOST, ignoreCase = true)
        ) {
            // Refuse all external network traffic outright
            return denyResponse(403, "External origin blocked")
        }

        val path = url.path ?: return denyResponse(404, "Not Found")
        return when {
            path.startsWith("/viewer/") -> serveBundledAsset(path.removePrefix("/viewer/"))
            path.startsWith("/doc/") -> serveDocumentStream(url)
            else -> denyResponse(404, "Not Found")
        }
    }

    private fun serveBundledAsset(relPath: String): WebResourceResponse {
        val normalized = relPath.trimStart('/')
        if (normalized.isEmpty() || normalized.contains("..")) {
            return denyResponse(403, "Invalid asset path")
        }

        val assetPath = "omnidoc/viewer/$normalized"
        return try {
            val stream = context.assets.open(assetPath)
            val mime = mimeTypeForPath(normalized)
            val headers = HashMap<String, String>().apply {
                put("Cache-Control", "no-store")
                if (mime == "text/html") {
                    put("Content-Security-Policy", STRICT_CSP)
                }
            }
            WebResourceResponse(mime, "utf-8", 200, "OK", headers, stream)
        } catch (_: Exception) {
            denyResponse(404, "Asset Missing")
        }
    }

    private fun serveDocumentStream(url: Uri): WebResourceResponse {
        val source = sourceProvider() ?: return denyResponse(404, "No active document")
        val totalLen = source.contentLength(context)
        val headers = HashMap<String, String>().apply {
            put("Cache-Control", "no-store")
            if (url.getQueryParameter("encoding") == "guess") {
                source.guessTextEncoding(context)?.let { put("X-OmniDoc-Encoding", it) }
            }
        }

        val piece = pieceAsked(url.getQueryParameter("from"), url.getQueryParameter("to"), totalLen)
        if (piece != null) {
            val whole = source.openStream(context) ?: return denyResponse(404, "Cannot open stream")
            if (!skipFully(whole, piece.first)) {
                whole.close()
                return denyResponse(416, "Range Not Satisfiable")
            }
            val length = piece.last - piece.first + 1
            headers["Content-Length"] = length.toString()
            return WebResourceResponse("application/octet-stream", null, 200, "OK", headers, BoundedInputStream(whole, length))
        }

        val stream = source.openStream(context) ?: return denyResponse(404, "Cannot open file")
        if (totalLen >= 0) {
            headers["Content-Length"] = totalLen.toString()
        }
        return WebResourceResponse("application/octet-stream", null, 200, "OK", headers, stream)
    }

    private fun skipFully(stream: InputStream, bytesToSkip: Long): Boolean {
        var remaining = bytesToSkip
        val scratch = ByteArray(8192)
        while (remaining > 0) {
            val skipped = stream.skip(remaining)
            if (skipped > 0) {
                remaining -= skipped
            } else {
                val read = stream.read(scratch, 0, minOf(scratch.size.toLong(), remaining).toInt())
                if (read < 0) return false
                remaining -= read
            }
        }
        return true
    }

    private fun mimeTypeForPath(path: String): String {
        return when (path.substringAfterLast('.', "").lowercase(Locale.US)) {
            "html", "htm" -> "text/html"
            "js", "mjs" -> "text/javascript"
            "css" -> "text/css"
            "json" -> "application/json"
            "wasm" -> "application/wasm"
            "woff2" -> "font/woff2"
            "woff" -> "font/woff"
            "ttf" -> "font/ttf"
            "svg" -> "image/svg+xml"
            "png" -> "image/png"
            "jpg", "jpeg" -> "image/jpeg"
            "gif" -> "image/gif"
            "webp" -> "image/webp"
            "bcmap" -> "application/octet-stream"
            else -> "application/octet-stream"
        }
    }

    private fun denyResponse(code: Int, reason: String): WebResourceResponse {
        return WebResourceResponse(
            "text/plain",
            "utf-8",
            code,
            reason,
            mapOf("Cache-Control" to "no-store"),
            ByteArrayInputStream(ByteArray(0))
        )
    }

    private class BoundedInputStream(
        delegate: InputStream,
        private var remaining: Long
    ) : FilterInputStream(delegate) {
        override fun read(): Int {
            if (remaining <= 0) return -1
            val b = super.read()
            if (b >= 0) remaining--
            return b
        }

        override fun read(b: ByteArray, off: Int, len: Int): Int {
            if (remaining <= 0) return -1
            val maxRead = minOf(len.toLong(), remaining).toInt()
            val n = super.read(b, off, maxRead)
            if (n > 0) remaining -= n
            return n
        }
    }
}
