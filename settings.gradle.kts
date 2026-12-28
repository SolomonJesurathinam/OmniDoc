pluginManagement {
    repositories {
        google()
        mavenCentral()
        gradlePluginPortal()
    }
}

dependencyResolutionManagement {
    repositoriesMode.set(RepositoriesMode.FAIL_ON_PROJECT_REPOS)
    repositories {
        google()
        mavenCentral()
    }
}

rootProject.name = "OmniDoc"

// The library: what reads and draws documents, and a viewer round it in Android views and one in Compose
include(":omnidoc-core")
include(":omnidoc-view")
include(":omnidoc-compose")

// An app to try it with, which is never published
include(":demo")
