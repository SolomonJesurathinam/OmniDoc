package com.solomonj.omnidoc.sample

import android.content.Context
import android.content.Intent
import android.graphics.Bitmap
import android.net.Uri
import android.os.Bundle
import android.widget.Toast
import androidx.activity.ComponentActivity
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.enableEdgeToEdge
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.foundation.Image
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.heightIn
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.foundation.selection.toggleable
import androidx.compose.material3.Button
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.Scaffold
import androidx.compose.material3.SegmentedButton
import androidx.compose.material3.SegmentedButtonDefaults
import androidx.compose.material3.SingleChoiceSegmentedButtonRow
import androidx.compose.material3.Switch
import androidx.compose.material3.Text
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.produceState
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.asImageBitmap
import androidx.compose.ui.layout.ContentScale
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.semantics.Role
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.solomonj.omnidoc.OmniDocConfig
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocMenuItem
import com.solomonj.omnidoc.OmniDocPreviews
import com.solomonj.omnidoc.OmniDocSource
import com.solomonj.omnidoc.compose.OmniDocViewer
import com.solomonj.omnidoc.view.OmniDocViewerActivity
import java.io.File

/** What was last chosen here, kept for the next time. */
class Settings(context: Context) {
    private val kept = context.getSharedPreferences("demo", Context.MODE_PRIVATE)

    var compose: Boolean
        get() = kept.getBoolean("compose", false)
        set(value) = kept.edit().putBoolean("compose", value).apply()

    var night: Boolean
        get() = kept.getBoolean("night", false)
        set(value) = kept.edit().putBoolean("night", value).apply()

    var features: Set<OmniDocFeature>
        get() = kept.getStringSet("features_2", null)?.mapNotNull { name -> OmniDocFeature.entries.firstOrNull { it.name == name } }?.toSet() ?: OmniDocFeature.standard()
        set(value) = kept.edit().putStringSet("features_2", value.map { it.name }.toSet()).apply()

    /** The features chosen, with a menu line of the demo's own. */
    fun config() = OmniDocConfig(features, listOf(OmniDocMenuItem(1, "A line your app adds", android.R.drawable.ic_menu_info_details)))
}

/** The Android views viewer, with an answer to the demo's own menu line. */
class ViewsActivity : OmniDocViewerActivity() {
    override fun onMenuItem(id: Int) = Toast.makeText(this, "Your app was told: $id", Toast.LENGTH_SHORT).show()
}

/** The Compose viewer. */
class ComposeActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        enableEdgeToEdge()
        super.onCreate(savedInstanceState)
        val path = intent.getStringExtra("path")
        val source = if (path != null) OmniDocSource.fromFile(File(path)) else OmniDocSource.fromUri(intent.data ?: return finish())
        val settings = Settings(this)
        val config = settings.config()
        setContent {
            OmniDocViewer(
                source = source, onClose = ::finish, config = config, nightMode = settings.night,
                onMenuItem = { Toast.makeText(this, "Your app was told: $it", Toast.LENGTH_SHORT).show() }
            )
        }
    }
}

class MainActivity : ComponentActivity() {
    private lateinit var settings: Settings

    override fun onCreate(savedInstanceState: Bundle?) {
        enableEdgeToEdge()
        super.onCreate(savedInstanceState)
        settings = Settings(this)
        setContent { MaterialTheme { Demo(settings, assets.list("samples").orEmpty().sorted(), ::openSample, ::open) } }
        if (savedInstanceState == null) opened(intent)
    }

    override fun onNewIntent(intent: Intent) {
        super.onNewIntent(intent)
        opened(intent)
    }

    /** A file another app gave this one. */
    private fun opened(intent: Intent) {
        if (intent.action == Intent.ACTION_VIEW) intent.data?.let(::open)
    }

    private fun openSample(name: String) {
        val file = sample(this, name)
        show(OmniDocSource.fromFile(file)) { putExtra("path", file.path) }
    }

    private fun open(uri: Uri) = show(OmniDocSource.fromUri(uri)) {
        data = uri
        addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
    }

    private fun show(source: OmniDocSource, compose: Intent.() -> Unit) {
        startActivity(
            if (settings.compose) Intent(this, ComposeActivity::class.java).apply(compose)
            else OmniDocViewerActivity.intent(this, ViewsActivity::class.java, source, settings.config(), settings.night)
        )
    }
}

@Composable
private fun Demo(settings: Settings, samples: List<String>, openSample: (String) -> Unit, open: (Uri) -> Unit) {
    var compose by remember { mutableStateOf(settings.compose) }
    var night by remember { mutableStateOf(settings.night) }
    var features by remember { mutableStateOf(settings.features) }
    val pick = rememberLauncherForActivityResult(ActivityResultContracts.OpenDocument()) { uri -> if (uri != null) open(uri) }

    Scaffold { room ->
        LazyColumn(Modifier.fillMaxSize().padding(room).padding(horizontal = 20.dp)) {
            item {
                Text("OmniDoc demo", fontSize = 24.sp, fontWeight = FontWeight.Bold, modifier = Modifier.padding(top = 16.dp, bottom = 12.dp))
                SingleChoiceSegmentedButtonRow(Modifier.fillMaxWidth()) {
                    listOf(false to "Android views", true to "Compose").forEachIndexed { i, (value, label) ->
                        SegmentedButton(compose == value, { compose = value; settings.compose = value }, SegmentedButtonDefaults.itemShape(i, 2)) { Text(label) }
                    }
                }
                Button({ pick.launch(arrayOf("*/*")) }, Modifier.fillMaxWidth().padding(vertical = 12.dp)) { Text("Open a file from this phone") }
                Text("Samples", fontWeight = FontWeight.Bold)
            }
            items(samples) { name ->
                Row(Modifier.fillMaxWidth().clickable { openSample(name) }.padding(vertical = 8.dp), verticalAlignment = Alignment.CenterVertically) {
                    Preview(name)
                    Text(name, Modifier.padding(start = 16.dp))
                }
                HorizontalDivider()
            }
            item {
                Spacer(Modifier.padding(8.dp))
                Text("What the viewer offers", fontWeight = FontWeight.Bold)
                Choice("Open in night mode", night) { night = it; settings.night = it }
            }
            items(OmniDocFeature.entries) { feature ->
                Choice(feature.name.lowercase().replace('_', ' ').replaceFirstChar(Char::uppercase), feature in features) { on ->
                    features = if (on) features + feature else features - feature
                    settings.features = features
                }
            }
        }
    }
}

/** The first page of a sample, drawn by the engine for lists such as this. */
@Composable
private fun Preview(name: String) {
    val context = LocalContext.current
    val picture by produceState<Bitmap?>(null, name) { value = OmniDocPreviews.of(context, OmniDocSource.fromFile(sample(context, name)), 220) }
    Box(Modifier.size(52.dp, 64.dp).border(1.dp, Color(0xFFD9DCE3)).background(Color.White), contentAlignment = Alignment.TopCenter) {
        picture?.let { Image(it.asImageBitmap(), null, Modifier.fillMaxSize(), contentScale = ContentScale.Fit) }
    }
}

/** A sample as a file of its own, which is written once. */
private fun sample(context: Context, name: String): File {
    val file = File(context.cacheDir, "samples/$name")
    if (!file.exists()) {
        file.parentFile?.mkdirs()
        context.assets.open("samples/$name").use { from -> file.outputStream().use { from.copyTo(it) } }
    }
    return file
}

@Composable
private fun Choice(label: String, on: Boolean, change: (Boolean) -> Unit) {
    Row(Modifier.fillMaxWidth().heightIn(min = 50.dp).toggleable(on, role = Role.Switch, onValueChange = change), verticalAlignment = Alignment.CenterVertically) {
        Text(label, Modifier.weight(1f))
        Switch(on, null)
    }
}
