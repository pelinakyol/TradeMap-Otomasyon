#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import json
import time
import threading
import webbrowser
import shutil
import sys
from http.server import HTTPServer, SimpleHTTPRequestHandler
from urllib.parse import urlparse, parse_qs, unquote
import pandas as pd
from datetime import datetime
import re
import tempfile

# Mevcut modüllerinizi import edin
try:
    from web_automation import setup_driver, process_and_save_data, combine_excel_files, trade_tabs, buttons_to_download
    from data_processing import normalize_turkish_chars
except ImportError as e:
    print(f"Modül import hatası: {e}")
    print("web_automation.py ve data_processing.py dosyalarının aynı klasörde olduğundan emin olun")
    sys.exit(1)

class TradeMapHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        self.base_directory = os.path.dirname(os.path.abspath(__file__))
        self.download_directory = os.path.join(self.base_directory, "trademap_data")
        self.projects_directory = os.path.join(self.download_directory, "Projects")
        
        for directory in [self.download_directory, self.projects_directory]:
            if not os.path.exists(directory):
                os.makedirs(directory)
                print(f"Klasör oluşturuldu: {directory}")
        
        super().__init__(*args, **kwargs)

    def log_message(self, format, *args):
        """HTTP log mesajlarını bastır"""
        pass

    def do_GET(self):
        parsed_path = urlparse(self.path)
        path = parsed_path.path
        
        if path == '/' or path == '':
            self.serve_main_page()
        elif path == '/download':
            self.serve_download_page()
        elif path == '/history':
            self.serve_history_page()
        elif path == '/data-viewer':
            self.serve_data_viewer_page()
        elif path == '/api/projects':
            self.serve_projects_api()
        elif path == '/api/files':
            self.serve_files_api()
        elif path.startswith('/api/table/'):
            self.serve_table_api()
        elif path.startswith('/api/full-table/'):
            self.serve_full_table_api()
        elif path.startswith('/api/filter/'):
            self.serve_filter_api()
        elif path.startswith('/api/download/'):
            self.serve_file_download()
        elif path == '/favicon.ico':
            self.send_response(204)
            self.end_headers()
        else:
            self.send_error(404, f"Path not found: {path}")

    def do_POST(self):
        parsed_path = urlparse(self.path)
        path = parsed_path.path
        
        if path == '/api/start_download':
            self.handle_download_request()
        elif path == '/api/add_country':
            self.handle_add_country_request()
        elif path.startswith('/api/delete_project/'):
            self.handle_delete_project()
        elif path.startswith('/api/delete_file/'):
            self.handle_delete_file()
        else:
            self.send_error(404, f"POST path not found: {path}")

    def serve_main_page(self):
        html_content = """<!DOCTYPE html>
<html lang="tr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>VeP TRADE</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; }
        .navbar { background: rgba(255, 255, 255, 0.95); backdrop-filter: blur(10px); padding: 1rem 0; box-shadow: 0 2px 20px rgba(0,0,0,0.1); }
        .nav-container { max-width: 1200px; margin: 0 auto; display: flex; justify-content: space-between; align-items: center; padding: 0 2rem; }
        .logo { font-size: 1.5rem; font-weight: bold; color: #333; }
        .nav-links { display: flex; gap: 2rem; }
        .nav-link { text-decoration: none; color: #333; font-weight: 500; padding: 0.5rem 1rem; border-radius: 8px; transition: all 0.3s ease; }
        .nav-link:hover, .nav-link.active { background: #667eea; color: white; }
        .container { max-width: 1200px; margin: 2rem auto; padding: 0 2rem; }
        .card { background: white; border-radius: 15px; padding: 2rem; margin-bottom: 2rem; box-shadow: 0 10px 30px rgba(0,0,0,0.1); animation: slideUp 0.6s ease; }
        @keyframes slideUp { from { opacity: 0; transform: translateY(30px); } to { opacity: 1; transform: translateY(0); } }
        .page-title { font-size: 2rem; color: white; text-align: center; margin-bottom: 2rem; text-shadow: 2px 2px 4px rgba(0,0,0,0.3); }
        .welcome-text { font-size: 1.1rem; line-height: 1.6; color: #555; margin-bottom: 2rem; }
        .feature-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 2rem; margin-top: 2rem; }
        .feature-card { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 2rem; border-radius: 15px; text-align: center; transition: transform 0.3s ease; }
        .feature-card:hover { transform: translateY(-5px); }
        .feature-icon { font-size: 3rem; margin-bottom: 1rem; }
        .feature-title { font-size: 1.3rem; font-weight: bold; margin-bottom: 1rem; }
        .feature-desc { font-size: 0.9rem; opacity: 0.9; }
        .status-bar { background: #f8f9fa; border: 1px solid #e9ecef; border-radius: 8px; padding: 1rem; margin-top: 2rem; }
        .status-title { font-weight: bold; color: #495057; margin-bottom: 0.5rem; }
        .status-text { color: #6c757d; }
    </style>
</head>
<body>
    <nav class="navbar">
        <div class="nav-container">
            <div class="logo">VeP TRADE</div>
            <div class="nav-links">
                <a href="/" class="nav-link active">Ana Sayfa</a>
                <a href="/download" class="nav-link">Yeni İşlem</a>
                <a href="/history" class="nav-link">Projeler</a>
                <a href="/data-viewer" class="nav-link">Veri Görüntüleyici</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <h1 class="page-title">Trade Map Otomatik Veri İndirme Sistemi</h1>
        
        <div class="card">
            <div class="welcome-text">
                Bu sistem, Trade Map'ten otomatik veri indirme ve analiz işlemlerini basitleştirir. 
                Kompleks veri işleme süreçlerini kullanıcı dostu bir arayüzle yönetebilirsiniz.
            </div>
            
            <div class="feature-grid">
                <div class="feature-card">
                    <div class="feature-icon">🚀</div>
                    <div class="feature-title">Otomatik İndirme</div>
                    <div class="feature-desc">Trade Map'ten ürün koduna göre tüm ticaret verilerini otomatik olarak indirin</div>
                </div>
                
                <div class="feature-card">
                    <div class="feature-icon">📊</div>
                    <div class="feature-title">Veri Birleştirme</div>
                    <div class="feature-desc">İndirilen tüm dosyaları tek bir kapsamlı Excel dosyasında birleştirin</div>
                </div>
                
                <div class="feature-card">
                    <div class="feature-icon">🗂️</div>
                    <div class="feature-title">Proje Yönetimi</div>
                    <div class="feature-desc">Her ürün kodu için ayrı projeler oluşturun ve organize edin</div>
                </div>
                
                <div class="feature-card">
                    <div class="feature-icon">📈</div>
                    <div class="feature-title">Gelişmiş Görüntüleme</div>
                    <div class="feature-desc">Tüm verilerinizi filtreleyerek görüntüleyin ve analiz edin</div>
                </div>
            </div>
            
            <div class="status-bar">
                <div class="status-title">Sistem Durumu</div>
                <div class="status-text" id="systemStatus">Sistem hazır. Yeni işlem başlatmak için üst menüden "Yeni İşlem"e tıklayın.</div>
            </div>
        </div>
    </div>

    <script>
        function updateStatus() {
            fetch('/api/projects')
                .then(response => response.json())
                .then(data => {
                    const statusText = document.getElementById('systemStatus');
                    if (data.projects && data.projects.length > 0) {
                        statusText.textContent = `${data.projects.length} proje bulundu. Projelerinizi görüntülemek için "Projeler" sekmesini ziyaret edin.`;
                    }
                })
                .catch(error => console.log('Status update error:', error));
        }
        updateStatus();
    </script>
</body>
</html>"""
        
        self.send_response(200)
        self.send_header('Content-type', 'text/html; charset=utf-8')
        self.send_header('Cache-Control', 'no-cache')
        self.end_headers()
        self.wfile.write(html_content.encode('utf-8'))

    def serve_download_page(self):
        html_content = """<!DOCTYPE html>
<html lang="tr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Yeni İşlem - Trade Map</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; }
        .navbar { background: rgba(255, 255, 255, 0.95); backdrop-filter: blur(10px); padding: 1rem 0; box-shadow: 0 2px 20px rgba(0,0,0,0.1); }
        .nav-container { max-width: 1200px; margin: 0 auto; display: flex; justify-content: space-between; align-items: center; padding: 0 2rem; }
        .logo { font-size: 1.5rem; font-weight: bold; color: #333; }
        .nav-links { display: flex; gap: 2rem; }
        .nav-link { text-decoration: none; color: #333; font-weight: 500; padding: 0.5rem 1rem; border-radius: 8px; transition: all 0.3s ease; }
        .nav-link:hover, .nav-link.active { background: #667eea; color: white; }
        .container { max-width: 800px; margin: 2rem auto; padding: 0 2rem; }
        .card { background: white; border-radius: 15px; padding: 2rem; margin-bottom: 2rem; box-shadow: 0 10px 30px rgba(0,0,0,0.1); }
        .page-title { font-size: 2rem; color: white; text-align: center; margin-bottom: 2rem; text-shadow: 2px 2px 4px rgba(0,0,0,0.3); }
        .form-group { margin-bottom: 1.5rem; }
        .form-label { display: block; font-weight: bold; color: #333; margin-bottom: 0.5rem; }
        .form-input { width: 100%; padding: 0.75rem; border: 2px solid #e9ecef; border-radius: 8px; font-size: 1rem; }
        .form-input:focus { outline: none; border-color: #667eea; }
        .btn { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 0.75rem 2rem; border: none; border-radius: 8px; font-size: 1rem; font-weight: bold; cursor: pointer; transition: transform 0.3s ease; margin-right: 1rem; }
        .btn:hover { transform: translateY(-2px); }
        .btn:disabled { opacity: 0.6; cursor: not-allowed; transform: none; }
        .btn-secondary { background: linear-gradient(135deg, #28a745 0%, #20c997 100%); }
        .status-log { background: #f8f9fa; border: 1px solid #e9ecef; border-radius: 8px; padding: 1rem; height: 300px; overflow-y: auto; font-family: monospace; font-size: 0.9rem; display: none; margin-top: 1rem; }
        .instructions { background: #d1ecf1; border: 1px solid #bee5eb; border-radius: 8px; padding: 1rem; margin-bottom: 1.5rem; color: #0c5460; }
        .warning-box { background: #fff3cd; border: 1px solid #ffeaa7; border-radius: 8px; padding: 1rem; margin-bottom: 1.5rem; color: #856404; }
        .second-phase { background: #d4edda; border: 1px solid #c3e6cb; border-radius: 8px; padding: 1.5rem; margin-top: 2rem; display: none; }
        .second-phase h3 { color: #155724; margin-bottom: 1rem; }
        .country-input-group { display: flex; gap: 0.5rem; margin-top: 1rem; }
        .country-input { flex: 1; }
    </style>
</head>
<body>
    <nav class="navbar">
        <div class="nav-container">
            <div class="logo">VeP TRADE</div>
            <div class="nav-links">
                <a href="/" class="nav-link">Ana Sayfa</a>
                <a href="/download" class="nav-link active">Yeni İşlem</a>
                <a href="/history" class="nav-link">Projeler</a>
                <a href="/data-viewer" class="nav-link">Veri Görüntüleyici</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <h1 class="page-title">Yeni Veri İndirme İşlemi</h1>
        
        <div class="card">
            <div class="instructions">
                <strong>Talimatlar:</strong><br>
                1. Trade Map'e giriş yapın ve tarayıcınızda ilgili ürün sayfasına gidin<br>
                2. Ürün kodunu aşağıya girin<br>
                3. "İndirme Başlat" butonuna tıklayın<br>
                4. Sistem otomatik olarak tüm verileri indirecek ve birleştirecektir
            </div>
            
            <div class="warning-box">
                <strong>Dikkat:</strong> İndirme işlemi başlamadan önce Trade Map sayfasında doğru ürüne gittiğinizden emin olun.
            </div>
            
            <form id="downloadForm">
                <div class="form-group">
                    <label for="productCode" class="form-label">Ürün Kodu:</label>
                    <input type="text" id="productCode" class="form-input" placeholder="Örn: 440131" required>
                </div>
                
                <button type="submit" class="btn" id="startBtn">İndirme Başlat</button>
            </form>
            
            <div class="second-phase" id="secondPhase">
                <h3>2. Aşama: Ülkeye Özel Veri Ekleme</h3>
                <p>Belirli bir ülke için de aynı verileri eklemek ister misiniz?</p>
                
                <div class="country-input-group">
                    <input type="text" id="countryName" class="form-input country-input" placeholder="Ülke adı (Örn: Turkey, Germany)">
                    <button type="button" class="btn btn-secondary" onclick="addCountryData()">Ülke Verisi Ekle</button>
                </div>
                
                <div style="margin-top: 1rem;">
                    <button type="button" class="btn" onclick="finishProcess()">İşlemi Tamamla</button>
                </div>
            </div>
            
            <div class="status-log" id="statusLog"></div>
        </div>
    </div>

    <script>
        let isDownloading = false;
        let currentProductCode = '';
        
        document.getElementById('downloadForm').addEventListener('submit', function(e) {
            e.preventDefault();
            if (!isDownloading) {
                startDownload();
            }
        });
        
        async function startDownload() {
            const productCode = document.getElementById('productCode').value.trim();
            if (!productCode) {
                alert('Lütfen ürün kodunu girin!');
                return;
            }
            
            currentProductCode = productCode;
            isDownloading = true;
            const startBtn = document.getElementById('startBtn');
            const statusLog = document.getElementById('statusLog');
            
            startBtn.disabled = true;
            startBtn.textContent = 'İndiriliyor...';
            statusLog.style.display = 'block';
            addStatusMessage('1. Aşama: Dünya verileri indiriliyor...');
            
            try {
                const response = await fetch('/api/start_download', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ product_code: productCode, countries: [] })
                });
                
                const data = await response.json();
                
                if (data.success) {
                    addStatusMessage('✅ 1. Aşama tamamlandı!');
                    document.getElementById('secondPhase').style.display = 'block';
                    addStatusMessage('2. Aşama için karar verebilirsiniz...');
                } else {
                    addStatusMessage('❌ Hata: ' + data.error);
                }
            } catch (error) {
                addStatusMessage('❌ Bağlantı hatası: ' + error.message);
            }
            
            isDownloading = false;
            startBtn.disabled = false;
            startBtn.textContent = 'İndirme Başlat';
        }
        
        async function addCountryData() {
            const countryName = document.getElementById('countryName').value.trim();
            if (!countryName) {
                alert('Lütfen ülke adını girin!');
                return;
            }
            
            if (!currentProductCode) {
                alert('Önce 1. aşamayı tamamlayın!');
                return;
            }
            
            addStatusMessage(`${countryName} için veri ekleniyor...`);
            
            try {
                const response = await fetch('/api/add_country', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ 
                        country_name: countryName, 
                        product_code: currentProductCode 
                    })
                });
                
                const data = await response.json();
                
                if (data.success) {
                    addStatusMessage(`✅ ${countryName} verileri eklendi!`);
                    document.getElementById('countryName').value = '';
                } else {
                    addStatusMessage('❌ Hata: ' + data.error);
                }
            } catch (error) {
                addStatusMessage('❌ Bağlantı hatası: ' + error.message);
            }
        }
        
        function finishProcess() {
            addStatusMessage('🎉 Tüm işlemler tamamlandı!');
            setTimeout(() => {
                window.location.href = '/history';
            }, 2000);
        }
        
        function addStatusMessage(message) {
            const statusLog = document.getElementById('statusLog');
            const timestamp = new Date().toLocaleTimeString();
            statusLog.innerHTML += `[${timestamp}] ${message}\\n`;
            statusLog.scrollTop = statusLog.scrollHeight;
        }
    </script>
</body>
</html>"""
        
        self.send_response(200)
        self.send_header('Content-type', 'text/html; charset=utf-8')
        self.send_header('Cache-Control', 'no-cache')
        self.end_headers()
        self.wfile.write(html_content.encode('utf-8'))

    def serve_history_page(self):
        html_content = """<!DOCTYPE html>
<html lang="tr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Projeler - Trade Map</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; }
        .navbar { background: rgba(255, 255, 255, 0.95); backdrop-filter: blur(10px); padding: 1rem 0; box-shadow: 0 2px 20px rgba(0,0,0,0.1); }
        .nav-container { max-width: 1200px; margin: 0 auto; display: flex; justify-content: space-between; align-items: center; padding: 0 2rem; }
        .logo { font-size: 1.5rem; font-weight: bold; color: #333; }
        .nav-links { display: flex; gap: 2rem; }
        .nav-link { text-decoration: none; color: #333; font-weight: 500; padding: 0.5rem 1rem; border-radius: 8px; transition: all 0.3s ease; }
        .nav-link:hover, .nav-link.active { background: #667eea; color: white; }
        .container { max-width: 1200px; margin: 2rem auto; padding: 0 2rem; }
        .card { background: white; border-radius: 15px; padding: 2rem; margin-bottom: 2rem; box-shadow: 0 10px 30px rgba(0,0,0,0.1); }
        .page-title { font-size: 2rem; color: white; text-align: center; margin-bottom: 2rem; text-shadow: 2px 2px 4px rgba(0,0,0,0.3); }
        .projects-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(350px, 1fr)); gap: 1.5rem; margin-bottom: 2rem; }
        .project-card { background: #f8f9fa; border: 2px solid #e9ecef; border-radius: 10px; padding: 1.5rem; transition: all 0.3s ease; }
        .project-card:hover { border-color: #667eea; transform: translateY(-2px); }
        .project-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 1rem; }
        .project-name { font-weight: bold; color: #333; font-size: 1.2rem; flex: 1; }
        .project-date { color: #666; font-size: 0.9rem; }
        .project-info { color: #666; font-size: 0.9rem; margin-bottom: 1rem; }
        .project-files { margin-bottom: 1rem; }
        .file-item { background: white; border: 1px solid #e9ecef; border-radius: 5px; padding: 0.5rem; margin-bottom: 0.5rem; display: flex; justify-content: space-between; align-items: center; }
        .file-name { font-size: 0.8rem; color: #333; flex: 1; }
        .file-size { font-size: 0.7rem; color: #666; margin-right: 0.5rem; }
        .project-actions { display: flex; gap: 0.5rem; flex-wrap: wrap; }
        .btn-small { background: #667eea; color: white; border: none; padding: 0.4rem 0.8rem; border-radius: 5px; cursor: pointer; font-size: 0.8rem; }
        .btn-small:hover { background: #5a67d8; }
        .btn-danger { background: #dc3545; }
        .btn-danger:hover { background: #c82333; }
        .btn-success { background: #28a745; }
        .btn-success:hover { background: #218838; }
        .no-projects { text-align: center; color: #6c757d; font-style: italic; padding: 2rem; }
        .loading { text-align: center; padding: 2rem; color: #6c757d; }
    </style>
</head>
<body>
    <nav class="navbar">
        <div class="nav-container">
            <div class="logo">VeP TRADE</div>
            <div class="nav-links">
                <a href="/" class="nav-link">Ana Sayfa</a>
                <a href="/download" class="nav-link">Yeni İşlem</a>
                <a href="/history" class="nav-link active">Projeler</a>
                <a href="/data-viewer" class="nav-link">Veri Görüntüleyici</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <h1 class="page-title">Projeler ve Dosyalar</h1>
        
        <div class="card">
            <h2 style="margin-bottom: 1.5rem; color: #333;">Ürün Kodlarına Göre Projeler</h2>
            <div id="projectsContainer" class="loading">Projeler yükleniyor...</div>
        </div>
    </div>

    <script>
        async function loadProjects() {
            try {
                const response = await fetch('/api/projects');
                const data = await response.json();
                
                const container = document.getElementById('projectsContainer');
                
                if (!data.projects || data.projects.length === 0) {
                    container.innerHTML = '<div class="no-projects">Henüz hiç proje yok. Yeni işlem başlatmak için "Yeni İşlem" sekmesini kullanın.</div>';
                    return;
                }
                
                const projectsHTML = data.projects.map(project => {
                    const filesHTML = project.files.map(file => `
                        <div class="file-item">
                            <span class="file-name">${file.name}</span>
                            <span class="file-size">${file.size}</span>
                            <button class="btn-small" onclick="viewFile('${project.name}', '${file.name}')">Görüntüle</button>
                        </div>
                    `).join('');
                    
                    return `
                        <div class="project-card">
                            <div class="project-header">
                                <div class="project-name">Ürün Kodu: ${project.name}</div>
                                <div class="project-date">${project.date}</div>
                            </div>
                            <div class="project-info">
                                Toplam ${project.files.length} dosya • ${project.totalSize}
                            </div>
                            <div class="project-files">
                                <strong>Dosyalar:</strong>
                                ${filesHTML}
                            </div>
                            <div class="project-actions">
                                ${project.hasCombinedFile ? 
                                    `<button class="btn-small btn-success" onclick="viewCombinedData('${project.name}')">Tüm Verileri Görüntüle</button>` : ''}
                                <button class="btn-small btn-danger" onclick="deleteProject('${project.name}')">Projeyi Sil</button>
                            </div>
                        </div>
                    `;
                }).join('');
                
                container.innerHTML = `<div class="projects-grid">${projectsHTML}</div>`;
            } catch (error) {
                document.getElementById('projectsContainer').innerHTML = 
                    '<div class="no-projects">Projeler yüklenirken hata oluştu: ' + error.message + '</div>';
            }
        }
        
        function viewFile(projectName, fileName) {
            window.open(`/data-viewer?project=${encodeURIComponent(projectName)}&file=${encodeURIComponent(fileName)}`, '_blank');
        }
        
        function viewCombinedData(projectName) {
            window.open(`/data-viewer?project=${encodeURIComponent(projectName)}&combined=true`, '_blank');
        }
        
        async function deleteProject(projectName) {
            if (!confirm(`"${projectName}" projesini ve tüm dosyalarını silmek istediğinizden emin misiniz?`)) {
                return;
            }
            
            try {
                const response = await fetch(`/api/delete_project/${encodeURIComponent(projectName)}`, {
                    method: 'POST'
                });
                
                const data = await response.json();
                
                if (data.success) {
                    alert('Proje başarıyla silindi!');
                    loadProjects();
                } else {
                    alert('Hata: ' + data.error);
                }
            } catch (error) {
                alert('Silme hatası: ' + error.message);
            }
        }
        
        loadProjects();
    </script>
</body>
</html>"""
        
        self.send_response(200)
        self.send_header('Content-type', 'text/html; charset=utf-8')
        self.send_header('Cache-Control', 'no-cache')
        self.end_headers()
        self.wfile.write(html_content.encode('utf-8'))

    def serve_data_viewer_page(self):
        html_content = """<!DOCTYPE html>
<html lang="tr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Veri Görüntüleyici - Trade Map</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); min-height: 100vh; }
        .navbar { background: rgba(255, 255, 255, 0.95); backdrop-filter: blur(10px); padding: 1rem 0; box-shadow: 0 2px 20px rgba(0,0,0,0.1); }
        .nav-container { max-width: 1200px; margin: 0 auto; display: flex; justify-content: space-between; align-items: center; padding: 0 2rem; }
        .logo { font-size: 1.5rem; font-weight: bold; color: #333; }
        .nav-links { display: flex; gap: 2rem; }
        .nav-link { text-decoration: none; color: #333; font-weight: 500; padding: 0.5rem 1rem; border-radius: 8px; transition: all 0.3s ease; }
        .nav-link:hover, .nav-link.active { background: #667eea; color: white; }
        .container { max-width: 1400px; margin: 2rem auto; padding: 0 2rem; }
        .card { background: white; border-radius: 15px; padding: 2rem; margin-bottom: 2rem; box-shadow: 0 10px 30px rgba(0,0,0,0.1); }
        .page-title { font-size: 2rem; color: white; text-align: center; margin-bottom: 2rem; text-shadow: 2px 2px 4px rgba(0,0,0,0.3); }
        .controls { display: flex; gap: 1rem; margin-bottom: 2rem; flex-wrap: wrap; align-items: center; }
        .form-group { display: flex; flex-direction: column; gap: 0.5rem; }
        .form-label { font-weight: bold; color: #333; }
        .form-select, .form-input { padding: 0.5rem; border: 2px solid #e9ecef; border-radius: 5px; font-size: 0.9rem; }
        .form-select:focus, .form-input:focus { outline: none; border-color: #667eea; }
        .btn { background: #667eea; color: white; border: none; padding: 0.5rem 1rem; border-radius: 5px; cursor: pointer; font-size: 0.9rem; }
        .btn:hover { background: #5a67d8; }
        .btn-success { background: #28a745; }
        .btn-success:hover { background: #218838; }
        .data-info { background: #d1ecf1; border: 1px solid #bee5eb; border-radius: 8px; padding: 1rem; margin-bottom: 1rem; color: #0c5460; }
        .table-container { background: white; border-radius: 10px; padding: 1rem; box-shadow: 0 5px 15px rgba(0,0,0,0.1); }
        .table-wrapper { max-height: 70vh; overflow: auto; border: 1px solid #dee2e6; border-radius: 5px; }
        .data-table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
        .data-table th, .data-table td { border: 1px solid #dee2e6; padding: 0.5rem; text-align: left; }
        .data-table th { background: #667eea; color: white; font-weight: bold; position: sticky; top: 0; z-index: 10; }
        .data-table tbody tr:nth-child(even) { background: #f8f9fa; }
        .data-table tbody tr:hover { background: #e3f2fd; }
        .loading { text-align: center; padding: 3rem; color: #6c757d; font-size: 1.1rem; }
        .error { text-align: center; padding: 2rem; color: #dc3545; }
        .filter-controls { display: flex; gap: 1rem; align-items: end; flex-wrap: wrap; }
        .export-btn { background: #28a745; }
    </style>
</head>
<body>
    <nav class="navbar">
        <div class="nav-container">
            <div class="logo">VeP TRADE</div>
            <div class="nav-links">
                <a href="/" class="nav-link">Ana Sayfa</a>
                <a href="/download" class="nav-link">Yeni İşlem</a>
                <a href="/history" class="nav-link">Projeler</a>
                <a href="/data-viewer" class="nav-link active">Veri Görüntüleyici</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <h1 class="page-title">Veri Görüntüleyici</h1>
        
        <div class="card">
            <div class="controls">
                <div class="form-group">
                    <label class="form-label">Proje Seç:</label>
                    <select id="projectSelect" class="form-select" onchange="loadProjectFiles()">
                        <option value="">Proje seçin...</option>
                    </select>
                </div>
                
                <div class="form-group">
                    <label class="form-label">Dosya Seç:</label>
                    <select id="fileSelect" class="form-select" onchange="loadFileData()">
                        <option value="">Dosya seçin...</option>
                    </select>
                </div>
                
                <div class="filter-controls">
                    <div class="form-group">
                        <label class="form-label">Yıl Filtresi:</label>
                        <select id="yearFilter" class="form-select">
                            <option value="">Tüm yıllar</option>
                            <option value="1">Son 1 yıl</option>
                            <option value="2">Son 2 yıl</option>
                            <option value="3">Son 3 yıl</option>
                            <option value="4">Son 4 yıl</option>
                            <option value="5">Son 5 yıl</option>
                        </select>
                    </div>
                    
                    <button class="btn" onclick="applyFilters()">Filtrele</button>
                    <button class="btn btn-success export-btn" onclick="exportData()">Excel İndir</button>
                </div>
            </div>
            
            <div id="dataInfo" class="data-info" style="display: none;">
                <strong>Veri Bilgisi:</strong> <span id="dataInfoText"></span>
            </div>
            
            <div class="table-container">
                <div id="tableContent" class="loading">
                    Proje ve dosya seçin...
                </div>
            </div>
        </div>
    </div>

    <script>
        let currentProject = '';
        let currentFile = '';
        let currentData = null;
        
        const urlParams = new URLSearchParams(window.location.search);
        const urlProject = urlParams.get('project');
        const urlFile = urlParams.get('file');
        const urlCombined = urlParams.get('combined');
        
        async function loadProjects() {
            try {
                const response = await fetch('/api/projects');
                const data = await response.json();
                
                const projectSelect = document.getElementById('projectSelect');
                projectSelect.innerHTML = '<option value="">Proje seçin...</option>';
                
                data.projects.forEach(project => {
                    const option = document.createElement('option');
                    option.value = project.name;
                    option.textContent = `Ürün Kodu: ${project.name}`;
                    projectSelect.appendChild(option);
                });
                
                if (urlProject) {
                    projectSelect.value = urlProject;
                    await loadProjectFiles();
                    
                    if (urlCombined) {
                        const fileSelect = document.getElementById('fileSelect');
                        for (let option of fileSelect.options) {
                            if (option.value.includes('TradeMap_TumVeriler')) {
                                fileSelect.value = option.value;
                                await loadFileData();
                                break;
                            }
                        }
                    } else if (urlFile) {
                        document.getElementById('fileSelect').value = urlFile;
                        await loadFileData();
                    }
                }
                
            } catch (error) {
                console.error('Proje yükleme hatası:', error);
            }
        }
        
        async function loadProjectFiles() {
            const projectName = document.getElementById('projectSelect').value;
            const fileSelect = document.getElementById('fileSelect');
            
            if (!projectName) {
                fileSelect.innerHTML = '<option value="">Dosya seçin...</option>';
                return;
            }
            
            currentProject = projectName;
            
            try {
                const response = await fetch('/api/projects');
                const data = await response.json();
                
                const project = data.projects.find(p => p.name === projectName);
                if (!project) return;
                
                fileSelect.innerHTML = '<option value="">Dosya seçin...</option>';
                
                const combinedFile = project.files.find(f => f.name.includes('TradeMap_TumVeriler'));
                if (combinedFile) {
                    const option = document.createElement('option');
                    option.value = combinedFile.name;
                    option.textContent = `🎯 ${combinedFile.name} (Tüm Veriler)`;
                    fileSelect.appendChild(option);
                }
                
                project.files.forEach(file => {
                    if (!file.name.includes('TradeMap_TumVeriler')) {
                        const option = document.createElement('option');
                        option.value = file.name;
                        option.textContent = file.name;
                        fileSelect.appendChild(option);
                    }
                });
                
            } catch (error) {
                console.error('Dosya yükleme hatası:', error);
            }
        }
        
        async function loadFileData() {
            const fileName = document.getElementById('fileSelect').value;
            const tableContent = document.getElementById('tableContent');
            
            if (!fileName || !currentProject) {
                tableContent.innerHTML = '<div class="loading">Proje ve dosya seçin...</div>';
                return;
            }
            
            currentFile = fileName;
            tableContent.innerHTML = '<div class="loading">Veri yükleniyor...</div>';
            
            try {
                const response = await fetch(`/api/full-table/${encodeURIComponent(currentProject)}/${encodeURIComponent(fileName)}`);
                const data = await response.json();
                
                if (!data.success) {
                    throw new Error(data.error);
                }
                
                currentData = data;
                displayTable(data);
                
            } catch (error) {
                tableContent.innerHTML = `<div class="error">Veri yüklenirken hata: ${error.message}</div>`;
            }
        }
        
        function displayTable(data) {
            const tableContent = document.getElementById('tableContent');
            const dataInfo = document.getElementById('dataInfo');
            const dataInfoText = document.getElementById('dataInfoText');
            
            if (!data.headers || data.headers.length === 0 || !data.rows || data.rows.length === 0) {
                tableContent.innerHTML = '<div class="error">Tablo boş veya veri yok</div>';
                return;
            }
            
            dataInfo.style.display = 'block';
            dataInfoText.textContent = `${data.rows.length} satır, ${data.headers.length} sütun`;
            
            const headerHTML = data.headers.map(header => `<th>${header || ''}</th>`).join('');
            const rowsHTML = data.rows.map(row => {
                const cellsHTML = row.map(cell => `<td>${cell || ''}</td>`).join('');
                return `<tr>${cellsHTML}</tr>`;
            }).join('');
            
            tableContent.innerHTML = `
                <div class="table-wrapper">
                    <table class="data-table">
                        <thead><tr>${headerHTML}</tr></thead>
                        <tbody>${rowsHTML}</tbody>
                    </table>
                </div>
            `;
        }
        
        async function applyFilters() {
            if (!currentProject || !currentFile) {
                alert('Önce proje ve dosya seçin!');
                return;
            }
            
            const yearFilter = document.getElementById('yearFilter').value;
            const tableContent = document.getElementById('tableContent');
            
            if (!yearFilter) {
                if (currentData) {
                    displayTable(currentData);
                }
                return;
            }
            
            tableContent.innerHTML = '<div class="loading">Filtreleniyor...</div>';
            
            try {
                const response = await fetch(`/api/filter/${encodeURIComponent(currentProject)}/${encodeURIComponent(currentFile)}?years=${yearFilter}`);
                const data = await response.json();
                
                if (!data.success) {
                    throw new Error(data.error);
                }
                
                displayTable(data);
                
            } catch (error) {
                tableContent.innerHTML = `<div class="error">Filtreleme hatası: ${error.message}</div>`;
            }
        }
        
        function exportData() {
            if (!currentProject || !currentFile) {
                alert('Önce proje ve dosya seçin!');
                return;
            }
            
            const yearFilter = document.getElementById('yearFilter').value;
            let url = `/api/download/${encodeURIComponent(currentProject)}/${encodeURIComponent(currentFile)}`;
            
            if (yearFilter) {
                url += `?years=${yearFilter}`;
            }
            
            window.open(url, '_blank');
        }
        
        loadProjects();
    </script>
</body>
</html>"""
        
        self.send_response(200)
        self.send_header('Content-type', 'text/html; charset=utf-8')
        self.send_header('Cache-Control', 'no-cache')
        self.end_headers()
        self.wfile.write(html_content.encode('utf-8'))

    def serve_projects_api(self):
        """Projeleri listeler"""
        try:
            projects = []
            if os.path.exists(self.projects_directory):
                for project_name in os.listdir(self.projects_directory):
                    project_path = os.path.join(self.projects_directory, project_name)
                    if os.path.isdir(project_path):
                        project_files = []
                        total_size = 0
                        has_combined_file = False
                        
                        for filename in os.listdir(project_path):
                            if filename.endswith(('.xlsx', '.xls')):
                                filepath = os.path.join(project_path, filename)
                                stat = os.stat(filepath)
                                size_kb = stat.st_size / 1024
                                total_size += size_kb
                                
                                if 'TradeMap_TumVeriler' in filename:
                                    has_combined_file = True
                                
                                project_files.append({
                                    'name': filename,
                                    'size': f"{size_kb:.1f} KB" if size_kb < 1024 else f"{size_kb/1024:.1f} MB"
                                })
                        
                        if project_files:
                            latest_time = max([os.path.getmtime(os.path.join(project_path, f['name'])) 
                                             for f in project_files])
                            
                            projects.append({
                                'name': project_name,
                                'date': time.ctime(latest_time),
                                'files': sorted(project_files, key=lambda x: x['name']),
                                'totalSize': f"{total_size:.1f} KB" if total_size < 1024 else f"{total_size/1024:.1f} MB",
                                'hasCombinedFile': has_combined_file
                            })
            
            projects.sort(key=lambda x: x['date'], reverse=True)
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({'projects': projects}, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"Proje listesi alınamadı: {str(e)}")

    def serve_files_api(self):
        """Eski dosya listesi API'si"""
        try:
            files = []
            if os.path.exists(self.download_directory):
                for filename in os.listdir(self.download_directory):
                    if filename.endswith(('.xlsx', '.xls')) and not filename.startswith('.'):
                        filepath = os.path.join(self.download_directory, filename)
                        stat = os.stat(filepath)
                        files.append({
                            'name': filename,
                            'size': f"{stat.st_size / 1024:.1f} KB",
                            'date': time.ctime(stat.st_mtime)
                        })
            
            files.sort(key=lambda x: x['name'], reverse=True)
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({'files': files}, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"Dosya listesi alınamadı: {str(e)}")

    def serve_table_api(self):
        """Excel tablosunu JSON olarak döndürür (ilk 100 satır)"""
        try:
            path_parts = self.path.split('/')
            if len(path_parts) >= 4:
                project_name = unquote(path_parts[3])
                filename = unquote(path_parts[4])
                filepath = os.path.join(self.projects_directory, project_name, filename)
            else:
                filename = unquote(path_parts[-1])
                filepath = os.path.join(self.download_directory, filename)
            
            if not os.path.exists(filepath):
                self.send_error_response("Dosya bulunamadı")
                return
            
            df = pd.read_excel(filepath)
            df = df.fillna('')
            
            if len(df) > 100:
                df = df.head(100)
            
            response_data = {
                'success': True,
                'headers': list(df.columns),
                'rows': df.values.tolist(),
                'total_rows': len(df)
            }
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps(response_data, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"Tablo yüklenemedi: {str(e)}")

    def serve_full_table_api(self):
        """Excel tablosunun tamamını JSON olarak döndürür"""
        try:
            path_parts = self.path.split('/')
            project_name = unquote(path_parts[3])
            filename = unquote(path_parts[4])
            filepath = os.path.join(self.projects_directory, project_name, filename)
            
            if not os.path.exists(filepath):
                self.send_error_response("Dosya bulunamadı")
                return
            
            df = pd.read_excel(filepath)
            df = df.fillna('')
            
            response_data = {
                'success': True,
                'headers': list(df.columns),
                'rows': df.values.tolist(),
                'total_rows': len(df)
            }
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps(response_data, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"Tablo yüklenemedi: {str(e)}")

    def serve_filter_api(self):
        """Tablo filtreleme API'si"""
        try:
            parsed_url = urlparse(self.path)
            path = parsed_url.path
            params = parse_qs(parsed_url.query)
            
            print(f"DEBUG Filter API - Full path: {self.path}")
            print(f"DEBUG Filter API - Clean path: {path}")
            print(f"DEBUG Filter API - Params: {params}")
            
            path_parts = [p for p in path.split('/') if p]
            print(f"DEBUG Filter API - Path parts: {path_parts}")
            
            if len(path_parts) < 4 or path_parts[0] != 'api' or path_parts[1] != 'filter':
                raise ValueError(f"Geçersiz URL yapısı: {path_parts}")
            
            project_name = unquote(path_parts[2])
            filename = unquote(path_parts[3])
            
            print(f"DEBUG Filter API - Project: {project_name}, File: {filename}")
            
            filepath = os.path.join(self.projects_directory, project_name, filename)
            print(f"DEBUG Filter API - Filepath: {filepath}")
            print(f"DEBUG Filter API - File exists: {os.path.exists(filepath)}")
            
            if not os.path.exists(filepath):
                raise FileNotFoundError(f"Dosya bulunamadı: {filepath} (Proje: {project_name}, Dosya: {filename})")
            
            df = pd.read_excel(filepath)
            print(f"DEBUG Filter API - DF shape: {df.shape}")
            
            if 'years' in params:
                years_count = int(params['years'][0])
                print(f"DEBUG Filter API - Applying filter for {years_count} years")
                df = self.apply_year_filter(df, years_count)
                print(f"DEBUG Filter API - Filtered DF shape: {df.shape}")
            
            df = df.fillna('')
            
            response_data = {
                'success': True,
                'headers': list(df.columns),
                'rows': df.values.tolist(),
                'total_rows': len(df)
            }
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps(response_data, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            error_msg = f"Filtreleme hatası: {str(e)}"
            print(f"ERROR Filter API: {error_msg}")
            self.send_error_response(error_msg)

    def apply_year_filter(self, df, years_count):
        """Son N yılın verilerini sütun bazında filtreler, tablo yapısını korur"""
        current_year = datetime.now().year  # 2025
        # Sütunlardan yılları tespit et
        years_in_columns = set()
        for col in df.columns:
            year_matches = re.findall(r'\b(\d{4})\b', str(col))
            for year in year_matches:
                try:
                    years_in_columns.add(int(year))
                except ValueError:
                    continue
        
        # En büyük yılı dinamik olarak belirle
        max_year = max(years_in_columns) if years_in_columns else current_year
        target_years = list(range(max_year - years_count + 1, max_year + 1))
        print(f"DEBUG Filter API - Target years: {target_years}")
        
        # Tüm sütunları başlangıçta koru
        columns_to_keep = []
        
        # Sütunları yıl bazında filtrele
        for col in df.columns:
            col_str = str(col).lower()
            year_matches = re.findall(r'\b(\d{4})\b', col_str)
            if not year_matches:
                # Yıl bilgisi içermeyen sütunlar her zaman korunur
                columns_to_keep.append(col)
            else:
                # Yıl içeren sütunlar için kontrol
                keep_column = False
                for year in year_matches:
                    try:
                        if int(year) in target_years:
                            keep_column = True
                            break
                    except ValueError:
                        continue
                if keep_column:
                    columns_to_keep.append(col)
        
        # Orijinal tablodan sadece seçilen sütunları al, satırları değiştirmiyoruz
        filtered_df = df[columns_to_keep]
        
        return filtered_df

    def serve_file_download(self):
        """Dosya indirme API'si"""
        try:
            parsed_url = urlparse(self.path)
            path = parsed_url.path
            params = parse_qs(parsed_url.query)
            
            print(f"DEBUG Download API - Full path: {self.path}")
            
            path_parts = [p for p in path.split('/') if p]
            
            print(f"DEBUG Download API - Path parts: {path_parts}")
            
            if len(path_parts) < 4 or path_parts[0] != 'api' or path_parts[1] != 'download':
                raise ValueError(f"Geçersiz URL yapısı: {path_parts}")
            
            project_name = unquote(path_parts[2])
            filename = unquote(path_parts[3])
            
            print(f"DEBUG Download API - Project: {project_name}, File: {filename}")
            
            filepath = os.path.join(self.projects_directory, project_name, filename)
            
            if not os.path.exists(filepath):
                raise FileNotFoundError(f"Dosya bulunamadı: {filepath}")
            
            if 'years' in params:
                df = pd.read_excel(filepath)
                years_count = int(params['years'][0])
                df_filtered = self.apply_year_filter(df, years_count)
                
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
                df_filtered.to_excel(temp_file.name, index=False)
                temp_file.close()
                
                with open(temp_file.name, 'rb') as f:
                    file_data = f.read()
                
                os.unlink(temp_file.name)
                
                base_name, ext = os.path.splitext(filename)
                new_filename = f"{base_name}_filtered_{years_count}years{ext}"
                
            else:
                with open(filepath, 'rb') as f:
                    file_data = f.read()
                new_filename = filename
            
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', f'attachment; filename="{new_filename}"')
            self.send_header('Content-Length', str(len(file_data)))
            self.end_headers()
            self.wfile.write(file_data)
            
        except Exception as e:
            error_msg = f"Dosya indirilemedi: {str(e)}"
            print(f"ERROR Download API: {error_msg}")
            self.send_error_response(error_msg)

    def handle_download_request(self):
        """İndirme isteğini işler"""
        try:
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            product_code = data.get('product_code', '').strip()
            countries = data.get('countries', [])
            
            if not product_code:
                self.send_error_response("Ürün kodu gerekli")
                return
            
            project_dir = os.path.join(self.projects_directory, product_code)
            if not os.path.exists(project_dir):
                os.makedirs(project_dir)
            
            def run_automation():
                try:
                    self.run_trademap_automation(product_code, countries, project_dir)
                except Exception as e:
                    print(f"Otomasyon hatası: {e}")
            
            automation_thread = threading.Thread(target=run_automation)
            automation_thread.daemon = True
            automation_thread.start()
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({
                'success': True, 
                'message': 'İndirme başlatıldı'
            }, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"İstek işlenemedi: {str(e)}")

    def handle_add_country_request(self):
        """Ülke ekleme isteğini işler"""
        try:
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            country_name = data.get('country_name', '').strip()
            product_code = data.get('product_code', '').strip()
            
            if not country_name or not product_code:
                self.send_error_response("Ülke adı ve ürün kodu gerekli")
                return
            
            project_dir = os.path.join(self.projects_directory, product_code)
            if not os.path.exists(project_dir):
                self.send_error_response("Proje bulunamadı. Önce ana indirme işlemini yapın.")
                return
            
            time.sleep(8)
            
            def run_country_automation():
                try:
                    self.run_country_automation(product_code, country_name, project_dir)
                except Exception as e:
                    print(f"Ülke ekleme hatası: {e}")
            
            automation_thread = threading.Thread(target=run_country_automation)
            automation_thread.daemon = True
            automation_thread.start()
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({
                'success': True, 
                'message': f'{country_name} için veri indirme başlatıldı'
            }, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"İstek işlenemedi: {str(e)}")

    def handle_delete_project(self):
        """Proje silme isteğini işler"""
        try:
            path_parts = self.path.split('/')
            project_name = unquote(path_parts[-1])
            project_path = os.path.join(self.projects_directory, project_name)
            
            if not os.path.exists(project_path):
                self.send_error_response("Proje bulunamadı")
                return
            
            shutil.rmtree(project_path)
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({
                'success': True, 
                'message': f'Proje "{project_name}" başarıyla silindi'
            }, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"Proje silinemedi: {str(e)}")

    def handle_delete_file(self):
        """Dosya silme isteğini işler"""
        try:
            path_parts = self.path.split('/')
            project_name = unquote(path_parts[-2])
            filename = unquote(path_parts[-1])
            
            file_path = os.path.join(self.projects_directory, project_name, filename)
            
            if not os.path.exists(file_path):
                self.send_error_response("Dosya bulunamadı")
                return
            
            os.remove(file_path)
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json; charset=utf-8')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({
                'success': True, 
                'message': f'Dosya "{filename}" başarıyla silindi'
            }, ensure_ascii=False).encode('utf-8'))
            
        except Exception as e:
            self.send_error_response(f"Dosya silinemedi: {str(e)}")

    def run_trademap_automation(self, product_code, countries, project_dir):
        """VeP TRADEunu çalıştırır"""
        print(f"VeP TRADEu başlatılıyor: {product_code}")
        
        temp_download_dir = os.path.join(self.download_directory, f"temp_{product_code}")
        if not os.path.exists(temp_download_dir):
            os.makedirs(temp_download_dir)
        
        driver = setup_driver(temp_download_dir)
        
        try:
            from selenium.webdriver.support.ui import WebDriverWait
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support import expected_conditions as EC
            
            wait = WebDriverWait(driver, 60)
            
            driver.get("https://www.trademap.org/Index.aspx")
            print("Trade Map açıldı")
            
            time.sleep(30)
            
            page_state = self.save_current_page_state(driver)
            
            self.download_trade_data_automated(driver, wait, product_code, "World", page_state, temp_download_dir)
            
            combine_excel_files(
                directory=temp_download_dir,
                product_code=product_code,
                reporter_country="World"
            )
            
            self.move_files_to_project(temp_download_dir, project_dir)
            
            print("Ana indirme tamamlandı!")
            
        except Exception as e:
            print(f"Otomasyon hatası: {e}")
        finally:
            try:
                driver.quit()
            except:
                pass
            
            if os.path.exists(temp_download_dir):
                shutil.rmtree(temp_download_dir)

    def run_country_automation(self, product_code, country_name, project_dir):
        """Belirli ülke için otomasyon çalıştır"""
        print(f"📍 {country_name} için otomasyon başlatılıyor...")
        
        temp_download_dir = os.path.join(self.download_directory, f"temp_{product_code}_{normalize_turkish_chars(country_name)}")
        if not os.path.exists(temp_download_dir):
            os.makedirs(temp_download_dir)
        
        driver = setup_driver(temp_download_dir)
        
        try:
            from selenium.webdriver.support.ui import WebDriverWait
            
            wait = WebDriverWait(driver, 60)
            
            driver.get("https://www.trademap.org/Index.aspx")
            time.sleep(30)
            
            page_state = self.save_current_page_state(driver)
            
            self.download_trade_data_automated(driver, wait, product_code, country_name, page_state, temp_download_dir)
            
            main_combined_file = None
            for filename in os.listdir(project_dir):
                if filename.startswith('TradeMap_TumVeriler') and filename.endswith('.xlsx'):
                    main_combined_file = os.path.join(project_dir, filename)
                    break
            
            if main_combined_file:
                for filename in os.listdir(temp_download_dir):
                    if filename.endswith('.xlsx'):
                        temp_file = os.path.join(temp_download_dir, filename)
                        target_file = os.path.join(project_dir, filename)
                        shutil.copy2(temp_file, target_file)
                
                combine_excel_files(
                    directory=project_dir,
                    product_code=product_code,
                    reporter_country=country_name,
                    append_mode=True
                )
            
            print(f"✅ {country_name} verileri eklendi!")
            
        except Exception as e:
            print(f"❌ {country_name} otomasyon hatası: {e}")
        finally:
            try:
                driver.quit()
            except:
                pass
            
            if os.path.exists(temp_download_dir):
                shutil.rmtree(temp_download_dir)

    def move_files_to_project(self, source_dir, target_dir):
        """Dosyaları kaynak klasörden hedef klasöre taşır"""
        try:
            if not os.path.exists(source_dir):
                return
            
            for filename in os.listdir(source_dir):
                if filename.endswith(('.xlsx', '.xls')):
                    source_file = os.path.join(source_dir, filename)
                    target_file = os.path.join(target_dir, filename)
                    shutil.move(source_file, target_file)
                    print(f"Taşındı: {filename}")
                    
        except Exception as e:
            print(f"Dosya taşıma hatası: {e}")

    def save_current_page_state(self, driver):
        """Mevcut sayfa durumunu kaydet"""
        try:
            current_url = driver.current_url
            page_title = driver.title
            return {'url': current_url, 'title': page_title}
        except Exception as e:
            print(f"Sayfa durumu kaydedilemedi: {e}")
            return None

    def restore_page_state(self, driver, wait, page_state):
        """Sayfa durumunu geri yükle"""
        if not page_state:
            return False
        
        try:
            driver.get(page_state['url'])
            time.sleep(8)
            
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support import expected_conditions as EC
            wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            
            print(f"Sayfa durumu geri yüklendi: {page_state['url'][:50]}...")
            return True
        except Exception as e:
            print(f"Sayfa durumu geri yüklenemedi: {e}")
            return False

    def download_trade_data_automated(self, driver, wait, product_code, country, page_state, download_dir):
        """Belirli ülke için ticaret verilerini indir"""
        try:
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support import expected_conditions as EC
            
            for trade_name, tab_id in trade_tabs.items():
                print(f"➡ {trade_name} sekmesi işleniyor...")
                
                if not self.restore_page_state(driver, wait, page_state):
                    print("Sayfa durumu geri yüklenemedi, işlem durduruluyor.")
                    continue
                
                trade_tab = wait.until(EC.element_to_be_clickable((By.ID, tab_id)))
                driver.execute_script("arguments[0].click();", trade_tab)
                time.sleep(6)
                
                remaining_buttons = [btn for btn in buttons_to_download.keys()]
                
                for name in remaining_buttons:
                    try:
                        full_trade_name = f"{normalize_turkish_chars(country).replace(' ', '')}_" + trade_name if country != "World" else trade_name
                        process_and_save_data(full_trade_name, name, driver, wait, download_dir)
                    except Exception as e:
                        print(f"⚠ {name} indirilemedi: {e}")
                    
                    if name != remaining_buttons[-1]:
                        print(f"↩ Sayfa durumu geri yükleniyor...")
                        if not self.restore_page_state(driver, wait, page_state):
                            print("Sayfa durumu geri yüklenemedi, devam ediliyor...")
                            driver.get(page_state['url'])
                            time.sleep(8)
                        
        except Exception as e:
            print(f"Veri indirme hatası: {e}")

    def send_error_response(self, error_message):
        """Hata yanıtı gönder"""
        self.send_response(500)
        self.send_header('Content-type', 'application/json; charset=utf-8')
        self.send_header('Cache-Control', 'no-cache')
        self.end_headers()
        self.wfile.write(json.dumps({
            'success': False, 
            'error': error_message
        }, ensure_ascii=False).encode('utf-8'))


def start_server():
    """HTTP sunucusunu başlat"""
    port = 8080
    server_address = ('', port)
    
    try:
        httpd = HTTPServer(server_address, TradeMapHandler)
        print(f"Web sunucusu başlatılıyor: http://localhost:{port}")
        
        def open_browser():
            time.sleep(1)
            webbrowser.open(f'http://localhost:{port}')
        
        browser_thread = threading.Thread(target=open_browser)
        browser_thread.daemon = True
        browser_thread.start()
        
        print("✅ Sunucu hazır! Tarayıcı otomatik açılacak...")
        print("🛑 Durdurmak için Ctrl+C tuşlarına basın")
        
        httpd.serve_forever()
        
    except KeyboardInterrupt:
        print("\n🛑 Sunucu kapatılıyor...")
    except Exception as e:
        print(f"❌ Sunucu hatası: {e}")
    finally:
        try:
            httpd.shutdown()
        except:
            pass


if __name__ == "__main__":
    print("=" * 64)
    print("🚀 Trade Map Web Arayüzü")
    print("=" * 64)
    print("Bu araç Trade Map verilerini web arayüzü üzerinden yönetmenizi sağlar.")
    print("=" * 64)
    
    try:
        start_server()
    except KeyboardInterrupt:
        print("\n⚠ Program kullanıcı tarafından durduruldu.")
    except Exception as e:
        print(f"\n❌ Beklenmeyen hata: {e}")
        print("Lütfen programı yeniden başlatın veya hata raporunu geliştiriciye iletin.")
    finally:
        print("🏁 Program sonlandırıldı.")
