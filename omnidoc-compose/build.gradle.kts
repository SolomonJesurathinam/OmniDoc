plugins {
    id("com.android.library")
    id("org.jetbrains.kotlin.android")
    id("org.jetbrains.kotlin.plugin.compose")
    id("maven-publish")
}

description = "A viewer for Office and PDF documents in Jetpack Compose, built on omnidoc-core."

android {
    namespace = "com.solomonj.omnidoc.compose"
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

    buildFeatures {
        compose = true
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
            artifactId = "omnidoc-compose"
            version = providers.gradleProperty("omnidoc.version").get()
            afterEvaluate { from(components["release"]) }
        }
    }
}

dependencies {
    api(project(":omnidoc-core"))
    implementation(platform("androidx.compose:compose-bom:2025.02.00"))
    implementation("androidx.activity:activity-compose:1.10.1")
    implementation("androidx.compose.ui:ui")
    implementation("androidx.compose.foundation:foundation")
    implementation("androidx.compose.material3:material3")
}
