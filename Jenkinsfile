pipeline {
    agent any

    options {
        timeout(time: 30, unit: 'MINUTES')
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
                stage('Python Lint, SAST & Audit') {
                    agent {
                        docker {
                            image 'python:3.10-slim'
                            reuseNode true
                        }
                    }
                    steps {
                        sh '''
                            python -m pip install --no-cache-dir ruff bandit pip-audit
                            ruff check backend/
                            bandit -r backend/ -x backend/tests -ll
                            pip-audit -r requirements.txt || echo "pip-audit menemukan peringatan dependensi (non-blocking)"
                        '''
                    }
                }

                stage('Frontend JS Syntax') {
                    agent {
                        docker {
                            image 'node:20-alpine'
                            reuseNode true
                        }
                    }
                    steps {
                        sh 'node --check frontend/script.js'
                    }
                }
            }
        }

        stage('Build Docker Image') {
            steps {
                sh "docker build -f Dockerfile.txt -t ${IMAGE_NAME}:${IMAGE_TAG} ."
            }
        }

        stage('Run Tests') {
            steps {
                sh '''
                    mkdir -p reports
                    docker run --rm \
                        -e ENABLE_YOLO=false \
                        -v "$PWD/backend/tests:/app/backend/tests:ro" \
                        -v "$PWD/backend/pytest.ini:/app/backend/pytest.ini:ro" \
                        -v "$PWD/backend/requirements-dev.txt:/app/backend/requirements-dev.txt:ro" \
                        -v "$PWD/reports:/app/reports" \
                        ${IMAGE_NAME}:${IMAGE_TAG} \
                        sh -c "pip install --no-cache-dir -r requirements-dev.txt && pytest -m 'not slow and not windows_only' --cov=. --cov-report=xml:/app/reports/coverage.xml --junitxml=/app/reports/junit.xml"
                '''
            }
        }

        stage('Container Smoke Test') {
            steps {
                sh '''
                    CID=$(docker run -d -p 127.0.0.1::7860 -e ENABLE_YOLO=false ${IMAGE_NAME}:${IMAGE_TAG})
                    trap "docker rm -f $CID >/dev/null 2>&1 || true" EXIT
                    PORT=$(docker port $CID 7860/tcp | head -1 | sed 's/.*://')
                    READY=0
                    for i in $(seq 1 30); do
                        if curl -sf -o /dev/null http://127.0.0.1:$PORT/; then
                            READY=1
                            break
                        fi
                        sleep 2
                    done
                    test "$READY" -eq 1
                    curl -sf -D - -o /dev/null http://127.0.0.1:$PORT/ | grep -i 'x-content-type-options: nosniff'
                '''
            }
        }
    }

    post {
        always {
            junit allowEmptyResults: false, testResults: 'reports/junit.xml'
            sh "docker rmi -f ${IMAGE_NAME}:${IMAGE_TAG} >/dev/null 2>&1 || true"
        }
    }
}
