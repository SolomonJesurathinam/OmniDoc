plugins {
    id("com.android.library")
    id("org.jetbrains.kotlin.android")
    id("maven-publish")
}

description = "A viewer for Office and PDF documents in plain Android views, built on omnidoc-core."

android {
    namespace = "com.solomonj.omnidoc.view"
    compileSdk = 36
    resourcePrefix = "omnidoc_"

    defaultConfig {
        minSdk = 26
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
            artifactId = "omnidoc-view"
            version = providers.gradleProperty("omnidoc.version").get()
            afterEvaluate { from(components["release"]) }
        }
    }
}

dependencies {
    api(project(":omnidoc-core"))
    api("androidx.activity:activity:1.10.1")
    implementation("androidx.core:core-ktx:1.16.0")
}
