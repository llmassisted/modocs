package com.modocs.feature.pdf

import android.content.Context
import android.graphics.Bitmap
import android.graphics.pdf.PdfRenderer as AndroidPdfRenderer
import android.net.Uri
import android.os.ParcelFileDescriptor
import android.util.LruCache
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.withContext

/**
 * Wrapper around Android's PdfRenderer that handles page rendering
 * with caching and thread safety.
 */
sealed class PdfOpenResult {
    data class Success(val wrapper: PdfRendererWrapper) : PdfOpenResult()
    data object PasswordRequired : PdfOpenResult()
    data class Failed(val message: String) : PdfOpenResult()
}

class PdfRendererWrapper private constructor(
    private val fileDescriptor: ParcelFileDescriptor,
    private val renderer: AndroidPdfRenderer,
) : AutoCloseable {

    val pageCount: Int = renderer.pageCount

    private val lock = Any()
    private var closed = false

    // Keep room for visible pages and PDFium's own image buffers.
    private val cacheBytes = minOf(Runtime.getRuntime().maxMemory() / 6, 48L * 1024 * 1024).toInt()
    private val pageCache = object : LruCache<CacheKey, Bitmap>(cacheBytes) {
        override fun sizeOf(key: CacheKey, value: Bitmap) = value.allocationByteCount
    }

    data class CacheKey(val pageIndex: Int, val width: Int)

    internal fun cachedPage(pageIndex: Int, renderWidth: Int): Bitmap? =
        pageCache.get(CacheKey(pageIndex, renderWidth))

    /**
     * Render a page at a given width, maintaining aspect ratio.
     * Cached for repeated access (scrolling back and forth).
     */
    suspend fun renderPage(pageIndex: Int, renderWidth: Int): Bitmap? {
        if (pageIndex < 0 || pageIndex >= pageCount) return null

        val cacheKey = CacheKey(pageIndex, renderWidth)
        pageCache.get(cacheKey)?.let { return it }

        return withContext(Dispatchers.IO) {
            synchronized(lock) {
                if (closed) return@withContext null
                pageCache.get(cacheKey)?.let { return@withContext it }

                try {
                    val bitmap = try {
                        renderBitmap(pageIndex, renderWidth, cacheBytes / 3)
                    } catch (_: OutOfMemoryError) {
                        pageCache.evictAll()
                        renderBitmap(pageIndex, renderWidth, cacheBytes / 12)
                    }
                    pageCache.put(cacheKey, bitmap)
                    bitmap
                } catch (_: OutOfMemoryError) {
                    null
                } catch (_: Exception) {
                    null
                }
            }
        }
    }

    private fun renderBitmap(pageIndex: Int, renderWidth: Int, maxBytes: Int): Bitmap =
        renderer.openPage(pageIndex).use { page ->
            val (width, height) = pdfPageSize(page.width, page.height, renderWidth, maxBytes)
            val bitmap = Bitmap.createBitmap(width, height, Bitmap.Config.ARGB_8888)
            bitmap.eraseColor(android.graphics.Color.WHITE)
            page.render(bitmap, null, null, AndroidPdfRenderer.Page.RENDER_MODE_FOR_DISPLAY)
            bitmap
        }

    /**
     * Get page dimensions without rendering (for layout calculations).
     */
    suspend fun getPageDimensions(pageIndex: Int): Pair<Int, Int>? {
        if (pageIndex < 0 || pageIndex >= pageCount) return null
        return withContext(Dispatchers.IO) {
            synchronized(lock) {
                if (closed) return@withContext null
                try {
                    renderer.openPage(pageIndex).use { page -> page.width to page.height }
                } catch (e: Exception) {
                    null
                }
            }
        }
    }

    override fun close() = synchronized(lock) {
        if (closed) return@synchronized
        closed = true
        // An outgoing page may still be drawing a cached bitmap.
        pageCache.evictAll()
        try { renderer.close() } catch (_: Exception) {}
        try { fileDescriptor.close() } catch (_: Exception) {}
    }

    companion object {
        /**
         * Open a PDF from a content URI.
         */
        suspend fun open(context: Context, uri: Uri): PdfOpenResult {
            return withContext(Dispatchers.IO) {
                // Both calls below can raise SecurityException but they mean
                // completely different things, so they are opened separately:
                // the resolver throws when the URI grant is gone, while
                // AndroidPdfRenderer throws when the document is encrypted.
                val fd = try {
                    context.contentResolver.openFileDescriptor(uri, "r")
                        ?: return@withContext PdfOpenResult.Failed("Cannot open file")
                } catch (_: SecurityException) {
                    return@withContext PdfOpenResult.Failed(
                        "No longer have permission to read this file. " +
                            "Open it again from the app or folder it came from."
                    )
                } catch (e: Exception) {
                    return@withContext PdfOpenResult.Failed(e.message ?: "Cannot open file")
                }

                try {
                    PdfOpenResult.Success(PdfRendererWrapper(fd, AndroidPdfRenderer(fd)))
                } catch (_: SecurityException) {
                    fd.closeQuietly()
                    PdfOpenResult.PasswordRequired
                } catch (_: OutOfMemoryError) {
                    fd.closeQuietly()
                    PdfOpenResult.Failed("Not enough memory to open this PDF")
                } catch (e: Exception) {
                    fd.closeQuietly()
                    PdfOpenResult.Failed(e.message ?: "Failed to open PDF")
                }
            }
        }

        private fun ParcelFileDescriptor.closeQuietly() {
            try { close() } catch (_: Exception) {}
        }

        /**
         * Open a PDF from a [File] (used for decrypted temp files).
         */
        suspend fun openFile(file: java.io.File): PdfOpenResult {
            return withContext(Dispatchers.IO) {
                val fd = try {
                    ParcelFileDescriptor.open(file, ParcelFileDescriptor.MODE_READ_ONLY)
                } catch (e: Exception) {
                    return@withContext PdfOpenResult.Failed(e.message ?: "Cannot open file")
                }

                try {
                    PdfOpenResult.Success(PdfRendererWrapper(fd, AndroidPdfRenderer(fd)))
                } catch (_: OutOfMemoryError) {
                    fd.closeQuietly()
                    PdfOpenResult.Failed("Not enough memory to open this PDF")
                } catch (e: Exception) {
                    fd.closeQuietly()
                    PdfOpenResult.Failed(e.message ?: "Failed to open PDF")
                }
            }
        }
    }
}
