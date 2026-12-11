package com.modocs.feature.pdf

import kotlin.math.sqrt

// ARGB_8888 uses four bytes per pixel. Limit both area and texture dimensions,
// including for very tall pages where a width cap alone does little.
internal fun pdfPageSize(width: Int, height: Int, requestedWidth: Int, maxBytes: Int): Pair<Int, Int> {
    require(width > 0 && height > 0 && requestedWidth > 0)
    val scale = minOf(
        requestedWidth.toDouble() / width,
        4096.0 / maxOf(width, height),
        sqrt(maxBytes / (4.0 * width * height)),
    )
    return (width * scale).toInt().coerceAtLeast(1) to (height * scale).toInt().coerceAtLeast(1)
}
