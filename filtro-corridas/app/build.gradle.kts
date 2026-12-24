plugins {
    id("com.android.application")
    id("org.jetbrains.kotlin.android")
}

android {
    namespace = "br.com.filtrocorridas"
    compileSdk = 35
    defaultConfig {
        applicationId = "br.com.filtrocorridas"
        minSdk = 30
        targetSdk = 35
        versionCode = 3
        versionName = "2.1"
    }
    buildTypes {
        debug { ndk { abiFilters += listOf("x86_64", "arm64-v8a") } }
        release {
            // Uso pessoal: assinado com a chave de debug da maquina que compila.
            signingConfig = signingConfigs.getByName("debug")
            ndk { abiFilters += (findProperty("abi") as String?)?.split(",") ?: listOf("arm64-v8a", "armeabi-v7a") }
            isMinifyEnabled = true
            isShrinkResources = true
            proguardFiles(getDefaultProguardFile("proguard-android-optimize.txt"), "proguard-rules.pro")
        }
    }
    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
    kotlinOptions { jvmTarget = "17" }
}

dependencies {
    implementation("com.google.android.material:material:1.12.0")
    implementation("com.google.mlkit:text-recognition:16.0.1")
    implementation(project(":core"))
}
