plugins {
    id("com.android.application") version "8.11.1" apply false
    id("com.android.library") version "8.11.1" apply false
    id("org.jetbrains.kotlin.android") version "2.1.20" apply false
    id("org.jetbrains.kotlin.plugin.compose") version "2.1.20" apply false
}

/*
 * The library goes to Maven Central, from .github/workflows/release.yml. "local" is a folder in this project, both for
 * trying a version out and for what centralBundle packs. The signing key comes from the signingKey and signingPassword
 * properties, which only the release workflow has; without them the packages are made unsigned.
 */
val localRepo = layout.buildDirectory.dir("repo")

val cleanLocalRepo by tasks.registering(Delete::class) {
    delete(localRepo)
}

subprojects {
    plugins.withId("maven-publish") {
        apply(plugin = "signing")

        // Maven Central asks for a javadoc file; the sources, which go up beside it, hold the notes on each class
        val javadocJar by tasks.registering(Jar::class) {
            archiveClassifier.set("javadoc")
            from(rootProject.files("README.md", "LICENSE"))
        }

        extensions.configure<PublishingExtension> {
            repositories {
                maven {
                    name = "local"
                    url = uri(localRepo)
                }
            }
            publications.withType<MavenPublication>().configureEach {
                artifact(javadocJar)
                pom {
                    name.set(project.name)
                    description.set(project.description)
                    url.set("https://github.com/SolomonJesurathinam/OmniDoc")
                    licenses {
                        license {
                            name.set("MIT License")
                            url.set("https://opensource.org/license/mit")
                        }
                        // What omnidoc-core carries with it: see THIRD_PARTY_LICENSES.md in its assets
                        if (project.name == "omnidoc-core") {
                            license {
                                name.set("Apache License, Version 2.0")
                                url.set("https://www.apache.org/licenses/LICENSE-2.0.txt")
                            }
                            license {
                                name.set("BSD 3-Clause License")
                                url.set("https://opensource.org/license/bsd-3-clause")
                            }
                            license {
                                name.set("SIL Open Font License 1.1")
                                url.set("https://openfontlicense.org")
                            }
                        }
                    }
                    developers {
                        developer {
                            id.set("SolomonJesurathinam")
                            name.set("Solomon J")
                            url.set("https://solomonj.com")
                        }
                    }
                    scm {
                        url.set("https://github.com/SolomonJesurathinam/OmniDoc")
                        connection.set("scm:git:https://github.com/SolomonJesurathinam/OmniDoc.git")
                        developerConnection.set("scm:git:ssh://git@github.com/SolomonJesurathinam/OmniDoc.git")
                    }
                }
            }
        }

        val signingKey = providers.gradleProperty("signingKey").orNull
        extensions.configure<SigningExtension> {
            isRequired = signingKey != null
            if (signingKey != null) {
                useInMemoryPgpKeys(signingKey, providers.gradleProperty("signingPassword").orNull)
                sign(extensions.getByType<PublishingExtension>().publications)
            }
        }

        tasks.withType<PublishToMavenRepository>().configureEach { mustRunAfter(cleanLocalRepo) }
    }
}

/** The one file Maven Central takes: all three parts of the library, with their signatures and checksums. */
tasks.register<Zip>("centralBundle") {
    dependsOn(cleanLocalRepo)
    dependsOn(listOf("core", "view", "compose").map { ":omnidoc-$it:publishReleasePublicationToLocalRepository" })
    from(localRepo) { exclude("**/maven-metadata.xml*") }
    destinationDirectory.set(layout.buildDirectory)
    archiveFileName.set("central-bundle.zip")
}
