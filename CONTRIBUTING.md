# Helping out

Thank you! Reports with a small document that shows the problem are as useful as code.

## Building
JDK 17 and the Android SDK (API 36). Open the folder in Android Studio and run `demo`, or:
```
./gradlew testDebugUnitTest :demo:installDebug
```

## Where things are
| Folder | What is in it |
| --- | --- |
| `omnidoc-core/src/main/java` | The Kotlin side: opening files, talking to the page, text extraction |
| `omnidoc-core/src/main/assets/omnidoc/viewer` | The page that reads and draws documents, in plain JavaScript |
| `docx-engine` | The Word engine, in TypeScript. Its own README says how to build it |
| `omnidoc-view`, `omnidoc-compose` | The two viewers, which share `OmniDocScreen` from the core: a feature goes into both |
| `demo` | The app to try things in. `scripts/generate_samples.py` makes its documents |

## Tests
| | What they check | How to run them |
| --- | --- | --- |
| **Unit** | Text extraction and knowing files by what is in them, without a phone | `./gradlew testDebugUnitTest` |
| **Smoke** | The demo on a phone or emulator: every kind of file, passwords, search, zoom, damaged files, both viewers. About a minute | `./gradlew :demo:connectedDebugAndroidTest` |
| **Regression** | All of the smoke tests, and every button in both viewers, every kind of lock, long and broken files, memory, and how pages look | `./gradlew :demo:connectedDebugAndroidTest -Pregression` |

- GitHub runs the unit and the smoke tests for each pull request. The regression tests are run on a phone before a release.
- The smoke and regression tests are in `demo/src/androidTest`. Unlock the phone first, and leave it alone while they run: they tap it, turn it, and read a few words aloud. Nothing is printed, sent or saved.
- They run on **every** phone connected, and take the demo off it at the end. For one phone only, set `ANDROID_SERIAL` to its number from `adb devices`.
- What passed and failed is in `demo/build/reports/androidTests/connected`.
- **A new file to open** is one line in `OpensTest.kt`, with its pages and some of its words, and the file in `demo/src/androidTest/assets`. The password of the locked ones is `omnitest`.
- **A fault that is fixed** gets a test, which should fail without the fix. One marked `@Regression` is left out of the smoke tests.
- **How pages look** is compared with the pictures in `demo/src/androidTest/assets/looks/<width of the screen>`, and left out on a phone with a screen of another width. Each run puts its own pictures in `demo/build/outputs/connected_android_test_additional_output`. Where a page is meant to look different, look at the new picture and copy it over the old one.
- **Files of your own** are tried too, if they are on the phone: `adb push <folder>/. /data/local/tmp/omnidoc-own`. They stay out of the repository, and the report has their numbers and not their names.

## Before a pull request
- For anything large, open an issue first, so that no work is wasted.
- One change to a pull request, with a test for what it changes. Run the smoke tests if it touches how documents open or look.
- For a change to how pages look, compare with Word, Excel or PowerPoint, and show pictures before and after.
- Keep the library small: talk about a new dependency before adding one.
- **Documents:** add only ones you made yourself. Never a customer's, an employer's, or one found on the web.
- **Code from elsewhere:** only under MIT, BSD, Apache-2.0 or a similar licence, named in `THIRD_PARTY_LICENSES.md`. No GPL or AGPL code, and none copied from other office apps.

What you send in is given under this project's MIT licence, or, inside `docx-engine`, under its Apache-2.0 licence.

Be kind and patient with one another; remarks that are not will be removed.

## Releasing (maintainer)
1. Raise `omnidoc.version` in `gradle.properties` and write what changed in `CHANGELOG.md`.
2. Run the unit and the regression tests, and try by hand what they cannot: a real print, a file sent to another app, and how the voice sounds. Then try the library: `./gradlew centralBundle` writes `build/repo`, which an app can name as a `maven { url = uri(...) }`.
3. Push the tag, such as `v1.0.1`. The Release workflow tests, signs and uploads it.
4. Look at it on [central.sonatype.com](https://central.sonatype.com/publishing) and press Publish. A published version can never be changed or taken back.

The workflow needs `SIGNING_KEY`, `SIGNING_PASSWORD`, `CENTRAL_USERNAME` and `CENTRAL_PASSWORD` as secrets of a GitHub environment named `release`.
