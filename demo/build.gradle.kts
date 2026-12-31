plugins {
    id("com.android.application")
    id("org.jetbrains.kotlin.android")
    id("org.jetbrains.kotlin.plugin.compose")
}

android {
    namespace = "com.solomonj.omnidoc.sample"
    compileSdk = 36

    defaultConfig {
        applicationId = "com.solomonj.omnidoc.sample"
        minSdk = 26
        targetSdk = 36
        versionCode = 2
        versionName = "1.1.0"
        testInstrumentationRunner = "androidx.test.runner.AndroidJUnitRunner"
        // The smoke tests alone, unless Gradle is given -Pregression
        if (!project.hasProperty("regression")) testInstrumentationRunnerArguments["notAnnotation"] = "com.solomonj.omnidoc.sample.Regression"
    }

    buildTypes {
        release {
            isMinifyEnabled = false
        }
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

    // The old Office files the core's own tests read
    sourceSets["androidTest"].assets.srcDir("../omnidoc-core/src/test/resources/old")
}

dependencies {
    // An app of your own takes one of these, not both
    implementation(project(":omnidoc-view"))
    implementation(project(":omnidoc-compose"))

    implementation("androidx.core:core-ktx:1.16.0")
    implementation("androidx.activity:activity-compose:1.10.1")

    implementation(platform("androidx.compose:compose-bom:2025.02.00"))
    implementation("androidx.compose.ui:ui")
    implementation("androidx.compose.foundation:foundation")
    implementation("androidx.compose.material3:material3")

    // For the tests on a phone, in src/androidTest: none of it is in the library
    androidTestImplementation("androidx.test:runner:1.7.0")
    androidTestImplementation("androidx.test.ext:junit:1.3.0")
    androidTestImplementation("androidx.test.uiautomator:uiautomator:2.3.0")
}
