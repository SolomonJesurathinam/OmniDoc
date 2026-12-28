package com.solomonj.omnidoc.view

import android.content.Context
import android.content.Intent
import android.net.Uri
import android.os.Bundle
import androidx.activity.ComponentActivity
import androidx.activity.OnBackPressedCallback
import androidx.activity.SystemBarStyle
import androidx.activity.enableEdgeToEdge
import com.solomonj.omnidoc.OmniDocConfig
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocMenuItem
import com.solomonj.omnidoc.OmniDocSource
import java.io.File

/**
 * A screen that shows one document, ready for an app to start:
 * `OmniDocViewerActivity.open(context, OmniDocSource.fromUri(uri))`.
 *
 * An app with menu lines of its own makes a class of this one, answers [onMenuItem], and starts that.
 */
open class OmniDocViewerActivity : ComponentActivity() {

    protected lateinit var viewer: OmniDocViewer
        private set

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        val source = sourceIn(intent)
        if (source == null) {
            finish()
            return
        }
        viewer = OmniDocViewer(this)
        viewer.onClose = { finish() }
        viewer.onMenuItem = ::onMenuItem
        viewer.onNightChanged = ::showNight
        setContentView(viewer)

        val back = object : OnBackPressedCallback(false) {
            override fun handleOnBackPressed() {
                viewer.back()
            }
        }
        viewer.onBackWanted = { back.isEnabled = it }
        onBackPressedDispatcher.addCallback(this, back)

        val night = intent.getBooleanExtra(NIGHT, false)
        showNight(night)
        viewer.open(source, configIn(intent), night)
    }

    /** A line of the app's own in the menu was tapped. */
    protected open fun onMenuItem(id: Int) {}

    private fun showNight(night: Boolean) {
        val clear = android.graphics.Color.TRANSPARENT
        val style = if (night) SystemBarStyle.dark(clear) else SystemBarStyle.light(clear, 0x66000000)
        enableEdgeToEdge(style, style)
    }

    override fun onStop() {
        super.onStop()
        if (::viewer.isInitialized) viewer.savePlace()
    }

    override fun onDestroy() {
        if (::viewer.isInitialized) viewer.close()
        super.onDestroy()
    }

    companion object {
        private const val PATH = "omnidoc.path"
        private const val NAME = "omnidoc.name"
        private const val NIGHT = "omnidoc.night"
        private const val FEATURES = "omnidoc.features"
        private const val ACCENT = "omnidoc.accent"
        private const val ITEM_IDS = "omnidoc.item.ids"
        private const val ITEM_TITLES = "omnidoc.item.titles"
        private const val ITEM_ICONS = "omnidoc.item.icons"

        /** Opens [source] on a screen of its own. */
        @JvmStatic
        @JvmOverloads
        fun open(context: Context, source: OmniDocSource, config: OmniDocConfig = OmniDocConfig(), nightMode: Boolean = false) {
            val intent = intent(context, OmniDocViewerActivity::class.java, source, config, nightMode)
            if (context !is android.app.Activity) intent.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
            context.startActivity(intent)
        }

        /** What starts [screen], this class or one made of it, with [source]. */
        @JvmStatic
        @JvmOverloads
        fun intent(
            context: Context,
            screen: Class<out OmniDocViewerActivity>,
            source: OmniDocSource,
            config: OmniDocConfig = OmniDocConfig(),
            nightMode: Boolean = false
        ): Intent = Intent(context, screen).apply {
            when (source) {
                is OmniDocSource.FromFile -> putExtra(PATH, source.file.absolutePath)
                is OmniDocSource.FromUri -> {
                    data = source.uri
                    putExtra(NAME, source.explicitFileName)
                    addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                }
            }
            putExtra(NIGHT, nightMode)
            putExtra(FEATURES, config.features.map { it.name }.toTypedArray())
            config.accentColor?.let { putExtra(ACCENT, it) }
            putExtra(ITEM_IDS, config.menuItems.map { it.id }.toIntArray())
            putExtra(ITEM_TITLES, config.menuItems.map { it.title }.toTypedArray())
            putExtra(ITEM_ICONS, config.menuItems.map { it.icon }.toIntArray())
        }

        private fun sourceIn(intent: Intent): OmniDocSource? {
            intent.getStringExtra(PATH)?.let { return OmniDocSource.fromFile(File(it)) }
            val uri: Uri = intent.data ?: return null
            return OmniDocSource.fromUri(uri, intent.getStringExtra(NAME))
        }

        private fun configIn(intent: Intent): OmniDocConfig {
            val features = intent.getStringArrayExtra(FEATURES)?.mapNotNull { name -> OmniDocFeature.entries.firstOrNull { it.name == name } }?.toSet()
            val ids = intent.getIntArrayExtra(ITEM_IDS) ?: IntArray(0)
            val titles = intent.getStringArrayExtra(ITEM_TITLES) ?: emptyArray()
            val icons = intent.getIntArrayExtra(ITEM_ICONS) ?: IntArray(0)
            return OmniDocConfig(
                features = features ?: OmniDocFeature.standard(),
                menuItems = ids.indices.filter { it < titles.size && it < icons.size }.map { OmniDocMenuItem(ids[it], titles[it], icons[it]) },
                accentColor = if (intent.hasExtra(ACCENT)) intent.getIntExtra(ACCENT, 0) else null
            )
        }
    }
}
