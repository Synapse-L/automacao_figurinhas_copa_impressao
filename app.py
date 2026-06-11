#!/usr/bin/env python
# -*- coding: utf-8 -*-

import os
import tempfile
import io
from flask import Flask, request, render_template, send_file, jsonify
from png_to_word_a4 import create_double_image_doc

app = Flask(__name__)
# Limitar upload a 16MB
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/convert', methods=['POST'])
def convert():
    if 'image' not in request.files:
        return jsonify({'error': 'Nenhuma imagem enviada.'}), 400
        
    file = request.files['image']
    if file.filename == '':
        return jsonify({'error': 'Nenhum arquivo selecionado.'}), 400
        
    if not file.filename.lower().endswith('.png'):
        return jsonify({'error': 'Por favor, envie apenas arquivos de imagem PNG.'}), 400
        
    try:
        margin = float(request.form.get('margin', 0.0))
    except ValueError:
        margin = 0.0
        
    preserve_aspect = request.form.get('aspect') == 'true'
    
    # Criar um diretório temporário para processar os arquivos
    temp_dir = tempfile.mkdtemp()
    input_path = os.path.join(temp_dir, 'input.png')
    
    # Determinar nome amigável para o arquivo de download
    filename_base = os.path.splitext(file.filename)[0]
    output_filename = f"{filename_base}_lado_a_lado.docx"
    output_path = os.path.join(temp_dir, output_filename)
    
    try:
        # Salvar o upload
        file.save(input_path)
        
        # Executar a conversão Word
        create_double_image_doc(
            image_path=input_path,
            output_path=output_path,
            margin_cm=margin,
            preserve_aspect=preserve_aspect
        )
        
        # Ler os bytes gerados
        with open(output_path, 'rb') as f:
            file_data = f.read()
            
        # Limpeza imediata dos arquivos temporários
        os.remove(input_path)
        os.remove(output_path)
        os.rmdir(temp_dir)
        
        # Enviar o arquivo docx gerado
        return send_file(
            io.BytesIO(file_data),
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=output_filename
        )
        
    except Exception as e:
        # Tentar limpar qualquer resquício em caso de erro
        try:
            if os.path.exists(input_path): os.remove(input_path)
            if os.path.exists(output_path): os.remove(output_path)
            if os.path.exists(temp_dir): os.rmdir(temp_dir)
        except:
            pass
        return jsonify({'error': f'Ocorreu um erro no processamento: {str(e)}'}), 500

if __name__ == '__main__':
    print("Iniciando o servidor Web do Proposal Pro...")
    print("Acesse http://127.0.0.1:5000 no seu navegador.")
    app.run(debug=True, port=5000)
