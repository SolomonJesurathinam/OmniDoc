package com.solomonj.omnidoc

import android.content.Context
import android.os.Bundle
import android.os.CancellationSignal
import android.os.ParcelFileDescriptor
import android.print.PageRange
import android.print.PrintAttributes
import android.print.PrintDocumentAdapter
import android.print.PrintDocumentInfo
import kotlin.concurrent.thread

/** Hands a PDF to the phone's printing as the file it is, so that it comes out as sharp as it was made. */
internal class OmniDocPdfPrint(private val context: Context, private val source: OmniDocSource, private val name: String) : PrintDocumentAdapter() {

    override fun onLayout(was: PrintAttributes?, now: PrintAttributes?, cancel: CancellationSignal?, done: LayoutResultCallback, extras: Bundle?) {
        if (cancel?.isCanceled == true) { done.onLayoutCancelled(); return }
        val info = PrintDocumentInfo.Builder(if (name.endsWith(".pdf", true)) name else "$name.pdf")
            .setContentType(PrintDocumentInfo.CONTENT_TYPE_DOCUMENT)
            .setPageCount(PrintDocumentInfo.PAGE_COUNT_UNKNOWN)
            .build()
        // The pages are what they are, whatever paper is chosen
        done.onLayoutFinished(info, was == null)
    }

    override fun onWrite(pages: Array<out PageRange>?, to: ParcelFileDescriptor, cancel: CancellationSignal, done: WriteResultCallback) {
        thread(name = "omnidoc-print") {
            try {
                source.openStream(context)!!.use { from ->
                    ParcelFileDescriptor.AutoCloseOutputStream(to).use { out ->
                        val some = ByteArray(64 * 1024)
                        while (!cancel.isCanceled) {
                            val n = from.read(some)
                            if (n < 0) break
                            out.write(some, 0, n)
                        }
                    }
                }
                if (cancel.isCanceled) done.onWriteCancelled() else done.onWriteFinished(arrayOf(PageRange.ALL_PAGES))
            } catch (e: Exception) {
                done.onWriteFailed(e.message)
            }
        }
    }
}
