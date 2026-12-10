package com.kantorku.office

import android.content.Context
import android.util.Base64
import org.json.JSONArray
import org.json.JSONObject
import java.io.File

class LocalFileStore(context: Context) {

    private val docsDir: File = File(context.filesDir, "office_docs").apply { mkdirs() }
    private val indexFile: File = File(docsDir, "index.json")

    @Synchronized
    private fun loadIndex(): JSONArray {
        if (!indexFile.exists()) return JSONArray()
        return try {
            JSONArray(indexFile.readText(Charsets.UTF_8))
        } catch (_: Exception) {
            JSONArray()
        }
    }

    @Synchronized
    private fun writeIndex(arr: JSONArray) {
        indexFile.writeText(arr.toString(), Charsets.UTF_8)
    }

    private fun safeId(id: String): String =
        id.replace(Regex("[^A-Za-z0-9_\\-]"), "_")

    @Synchronized
    fun listDocsJson(): String {
        val arr = loadIndex()
        val valid = JSONArray()
        for (i in 0 until arr.length()) {
            val item = arr.optJSONObject(i) ?: continue
            val id = item.optString("id")
            val ext = item.optString("extension", "bin")
            val file = File(docsDir, "${safeId(id)}.$ext")
            if (file.exists()) {
                item.put("size", file.length())
                valid.put(item)
            }
        }
        return valid.toString()
    }

    @Synchronized
    fun saveDoc(id: String, name: String, kind: String, extension: String, base64: String): String {
        val cleanId = safeId(id)
        val cleanExt = extension.lowercase().replace(Regex("[^a-z0-9]"), "")
        val bytes = Base64.decode(base64, Base64.DEFAULT)
        val targetFile = File(docsDir, "$cleanId.$cleanExt")
        targetFile.writeBytes(bytes)

        val now = System.currentTimeMillis()
        val meta = JSONObject().apply {
            put("id", cleanId)
            put("name", name)
            put("kind", kind)
            put("extension", cleanExt)
            put("updatedAt", now)
            put("size", bytes.size.toLong())
        }

        val current = loadIndex()
        val updated = JSONArray()
        updated.put(meta)
        for (i in 0 until current.length()) {
            val item = current.optJSONObject(i) ?: continue
            if (item.optString("id") != cleanId) {
                updated.put(item)
            }
        }
        writeIndex(updated)
        return meta.toString()
    }

    @Synchronized
    fun readDocJson(id: String): String {
        val cleanId = safeId(id)
        val arr = loadIndex()
        for (i in 0 until arr.length()) {
            val item = arr.optJSONObject(i) ?: continue
            if (item.optString("id") == cleanId) {
                val ext = item.optString("extension", "bin")
                val file = File(docsDir, "$cleanId.$ext")
                if (!file.exists()) return ""
                val b64 = Base64.encodeToString(file.readBytes(), Base64.NO_WRAP)
                return JSONObject().apply {
                    put("meta", item)
                    put("base64", b64)
                }.toString()
            }
        }
        return ""
    }

    @Synchronized
    fun deleteDoc(id: String): Boolean {
        val cleanId = safeId(id)
        val arr = loadIndex()
        val updated = JSONArray()
        var deleted = false
        for (i in 0 until arr.length()) {
            val item = arr.optJSONObject(i) ?: continue
            if (item.optString("id") == cleanId) {
                val ext = item.optString("extension", "bin")
                File(docsDir, "$cleanId.$ext").delete()
                deleted = true
            } else {
                updated.put(item)
            }
        }
        writeIndex(updated)
        return deleted
    }

    @Synchronized
    fun renameDoc(id: String, newName: String): Boolean {
        val cleanId = safeId(id)
        val arr = loadIndex()
        var found = false
        for (i in 0 until arr.length()) {
            val item = arr.optJSONObject(i) ?: continue
            if (item.optString("id") == cleanId) {
                item.put("name", newName)
                item.put("updatedAt", System.currentTimeMillis())
                found = true
            }
        }
        if (found) writeIndex(arr)
        return found
    }
}
