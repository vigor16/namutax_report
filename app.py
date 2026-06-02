"""
재무보고서 자동생성 웹앱
Flask 백엔드: 엑셀 업로드 → 보고서 생성 → 다운로드
"""
import os, re, tempfile, uuid
from flask import Flask, request, jsonify, send_file, render_template
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB

ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def detect_files(files):
    """
    업로드된 파일 목록에서 A/B 업체 파일 자동 감지
    파일명 기준:
      B_기간별... / B_손익... / B_재무상태표... → B업체
      나머지 → A업체
    반환: {'a_monthly':..., 'a_pl':..., 'a_bs':..., 'b_monthly':..., 'b_pl':..., 'b_bs':...}
           단일업체면 b_* = None
    """
    result = {
        'a_monthly': None, 'a_pl': None, 'a_bs': None,
        'b_monthly': None, 'b_pl': None, 'b_bs': None,
    }

    for path, original_name in files:
        name = original_name.lower()
        is_b = os.path.basename(name).startswith('b_')

        if '기간별' in name or '월별' in name:
            if is_b: result['b_monthly'] = path
            else:    result['a_monthly'] = path
        elif '손익계산서' in name or '손익' in name:
            if is_b: result['b_pl'] = path
            else:    result['a_pl'] = path
        elif '재무상태표' in name or '재무' in name:
            if is_b: result['b_bs'] = path
            else:    result['a_bs'] = path

    return result


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/generate', methods=['POST'])
def generate():
    if 'files' not in request.files:
        return jsonify({'error': '파일이 없습니다.'}), 400

    uploaded = request.files.getlist('files')
    if not uploaded:
        return jsonify({'error': '파일을 선택해주세요.'}), 400

    # 임시 디렉토리에 저장
    tmpdir = tempfile.mkdtemp()
    saved_files = []

    try:
        for f in uploaded:
            if f and f.filename and allowed_file(f.filename):
                fname = secure_filename(f.filename)
                fpath = os.path.join(tmpdir, fname)
                f.save(fpath)
                saved_files.append((fpath, f.filename))

        if not saved_files:
            return jsonify({'error': 'xlsx 파일만 업로드 가능합니다.'}), 400

        # 파일 자동 감지
        file_map = detect_files(saved_files)

        # A업체 필수 파일 확인
        if not file_map['a_monthly'] or not file_map['a_bs']:
            return jsonify({
                'error': '파일이 부족합니다.\n'
                         '필요한 파일:\n'
                         '• 기간별손익계산서_월별.xlsx\n'
                         '• 손익계산서_과목별.xlsx (선택)\n'
                         '• 재무상태표_과목별.xlsx\n'
                         '(B업체는 파일명 앞에 B_ 붙이세요)'
            }), 400

        # a_pl이 없으면 a_monthly로 대체
        if not file_map['a_pl']:
            file_map['a_pl'] = file_map['a_monthly']

        # 단일업체 모드 vs 합산 모드
        is_dual = file_map['b_monthly'] is not None and file_map['b_bs'] is not None
        if is_dual and not file_map['b_pl']:
            file_map['b_pl'] = file_map['b_monthly']

        # 보고서 생성
        import sys
        sys.path.insert(0, os.path.dirname(__file__))
        from generate_report import generate_report

        out_path = os.path.join(tmpdir, f'재무보고서_{uuid.uuid4().hex[:8]}.xlsx')

        if is_dual:
            generate_report(
                file_map['a_monthly'], file_map['a_pl'], file_map['a_bs'],
                file_map['b_monthly'], file_map['b_pl'], file_map['b_bs'],
                out=out_path
            )
        else:
            # 단일업체: B에 A 데이터 복사해서 실행 (합산=A만)
            generate_report(
                file_map['a_monthly'], file_map['a_pl'], file_map['a_bs'],
                file_map['a_monthly'], file_map['a_pl'], file_map['a_bs'],
                out=out_path, single_company=True
            )

        return send_file(
            out_path,
            as_attachment=True,
            download_name='재무보고서.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'detail': traceback.format_exc()}), 500

    finally:
        # 임시파일 정리 (출력파일은 send_file 후 삭제)
        import threading, time, shutil
        def cleanup():
            time.sleep(10)
            try: shutil.rmtree(tmpdir, ignore_errors=True)
            except: pass
        threading.Thread(target=cleanup, daemon=True).start()


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
