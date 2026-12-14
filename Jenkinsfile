pipeline {
    agent any

    options {
        timeout(time: 45, unit: 'MINUTES')
        timestamps()
        disableConcurrentBuilds()
        buildDiscarder(logRotator(numToKeepStr: '15'))
    }

    environment {
        IMAGE_NAME = "documorph-app"
        IMAGE_TAG = "${env.BUILD_NUMBER ?: 'latest'}"
        ENABLE_YOLO = "false"
    }

    stages {
        stage('Checkout') {
            steps {
                checkout scm
            }
        }

        stage('Lint & Security Check') {
            parallel {
                stage('Python Lint & SAST') {
                    steps {
                        powershell '''
                            $ErrorActionPreference = "Stop"
                            ruff check backend/
                            if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
                            bandit -r backend/ -x backend/tests -ll
                            if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
                        '''
                    }
                }

                stage('Frontend JS Syntax') {
                    steps {
                        powershell '''
                            $ErrorActionPreference = "Stop"
                            node --check frontend/script.js
                            if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
                        '''
                    }
                }
            }
        }

        stage('Run Tests') {
            steps {
                powershell '''
                    $ErrorActionPreference = "Stop"
                    New-Item -ItemType Directory -Force -Path reports | Out-Null
                    Push-Location backend
                    try {
                        python -m pytest -m "not slow and not windows_only" --junitxml=../reports/junit.xml
                        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
                    } finally {
                        Pop-Location
                    }
                '''
            }
            post {
                always {
                    junit allowEmptyResults: false, testResults: 'reports/junit.xml'
                }
            }
        }

        stage('Build Docker Image') {
            steps {
                retry(3) {
                    powershell '''
                        $ErrorActionPreference = "Stop"
                        docker build -f Dockerfile.txt -t "${env:IMAGE_NAME}:${env:IMAGE_TAG}" .
                        if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
                    '''
                }
            }
        }

        stage('Container Smoke Test') {
            steps {
                powershell '''
                    $ErrorActionPreference = "Stop"
                    $cid = (docker run -d -p 127.0.0.1::7860 -e ENABLE_YOLO=false "${env:IMAGE_NAME}:${env:IMAGE_TAG}").Trim()
                    if ($LASTEXITCODE -ne 0 -or -not $cid) { throw "Gagal menjalankan container Docker" }

                    try {
                        $portLine = (docker port $cid 7860/tcp | Select-Object -First 1)
                        $port = ($portLine -split ':')[-1].Trim()
                        $ready = $false

                        for ($i = 0; $i -lt 30; $i++) {
                            try {
                                $resp = Invoke-WebRequest -Uri "http://127.0.0.1:$port/" -UseBasicParsing -TimeoutSec 3
                                if ($resp.StatusCode -eq 200) {
                                    $headerVal = $resp.Headers["X-Content-Type-Options"]
                                    if ($headerVal -ne "nosniff") {
                                        throw "Header X-Content-Type-Options tidak sesuai: $headerVal"
                                    }
                                    $ready = $true
                                    break
                                }
                            } catch {
                                Start-Sleep -Seconds 2
                            }
                        }

                        if (-not $ready) {
                            throw "Container smoke test gagal merespons HTTP 200 pada port $port"
                        }
                        Write-Output "Container smoke test OK pada port $port"
                    } finally {
                        docker rm -f $cid | Out-Null
                    }
                '''
            }
        }
    }

    post {
        always {
            powershell '''
                docker rmi -f "${env:IMAGE_NAME}:${env:IMAGE_TAG}" 2>$null | Out-Null
            '''
        }
    }
}
