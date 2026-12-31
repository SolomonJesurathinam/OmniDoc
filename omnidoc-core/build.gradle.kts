plugins {
    id("com.android.library")
    id("org.jetbrains.kotlin.android")
    id("maven-publish")
}

description = "Reads and draws Word, Excel, PowerPoint, OpenDocument and PDF files on Android, offline. Also gives their plain text."

android {
    namespace = "com.solomonj.omnidoc"
    compileSdk = 36
    resourcePrefix = "omnidoc_"

    defaultConfig {
        minSdk = 26
        consumerProguardFiles("consumer-rules.pro")
    }

    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }

    kotlinOptions {
        jvmTarget = "17"
    }

    testOptions {
        unitTests.isReturnDefaultValues = true
    }

    publishing {
        singleVariant("release") {
            withSourcesJar()
        }
    }
}

publishing {
    publications {
        register<MavenPublication>("release") {
            groupId = "com.solomonj.omnidoc"
            artifactId = "omnidoc-core"
            version = providers.gradleProperty("omnidoc.version").get()
            afterEvaluate { from(components["release"]) }
        }
    }
}

dependencies {
    api("org.jetbrains.kotlinx:kotlinx-coroutines-android:1.9.0")
    implementation("androidx.core:core-ktx:1.16.0")

    testImplementation("junit:junit:4.13.2")
    // Android's own is a stub on the computer the tests are run on
    testImplementation("org.json:json:20240303")
}
