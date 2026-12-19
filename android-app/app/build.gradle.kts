import java.util.Properties

plugins {
    alias(libs.plugins.android.application)
}

// Upload-key details live in keystore.properties (project root), never in git.
val keyProps = Properties().apply {
    val f = rootProject.file("keystore.properties")
    if (f.exists()) f.inputStream().use { load(it) }
}

android {
    namespace = "com.achalanacademy.app"
    compileSdk {
        version = release(37)
    }

    defaultConfig {
        applicationId = "com.achalanacademy.app"
        minSdk = 24
        targetSdk = 37
        versionCode = 1
        versionName = "1.0"
    }

    signingConfigs {
        create("upload") {
            if (keyProps.isNotEmpty()) {
                storeFile = rootProject.file(keyProps.getProperty("storeFile"))
                storePassword = keyProps.getProperty("storePassword")
                keyAlias = keyProps.getProperty("keyAlias")
                keyPassword = keyProps.getProperty("keyPassword")
            }
        }
    }

    buildTypes {
        release {
            optimization {
                enable = false
            }
            // Sign only when keystore.properties is present (local builds).
            // GitHub builds an unsigned bundle, which is signed afterwards with the upload key.
            if (keyProps.isNotEmpty()) {
                signingConfig = signingConfigs.getByName("upload")
            }
        }
    }
    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
}
