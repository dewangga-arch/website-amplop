<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Aplikasi Otomasi Dokumen Desa Permata</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <link rel="stylesheet" href="{{ url_for('static', filename='style.css') }}">
</head>
<body>
    <div class="container mt-5">
        <h1 class="text-center mb-4">Otomasi Dokumen Desa Permata</h1>

        <!-- Flash messages -->
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }} alert-dismissible fade show" role="alert">
                        {{ message }}
                        <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="Close"></button>
                    </div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <!-- File upload form -->
        <form method="post" enctype="multipart/form-data" class="mb-4" id="uploadForm">
            <div class="row g-3 align-items-center">
                <div class="col-md-4">
                    <label for="file" class="form-label">Pilih File Excel</label>
                    <input type="file" class="form-control" id="file" name="file" accept=".xlsx,.xlsm" required>
                </div>
            </div>
        </form>

        <!-- Operator selection and actions -->
        {% if operators %}
            <form method="post">
                <input type="hidden" name="file_path" value="{{ file_path }}">
                <div class="row g-3 align-items-center mb-4">
                    <div class="col-md-4">
                        <label for="operator" class="form-label">Pilih Operator</label>
                        <select class="form-select" id="operator" name="operator" required>
                            <option value="" disabled selected>Pilih operator</option>
                            {% for operator in operators %}
                                <option value="{{ operator }}">{{ operator }}</option>
                            {% endfor %}
                        </select>
                    </div>
                    <div class="col-md-2">
                        <button type="submit" formaction="{{ url_for('generate_ba') }}" class="btn btn-success w-100 mt-4">Generate BA</button>
                    </div>
                    <div class="col-md-2">
                        <button type="submit" formaction="{{ url_for('generate_envelope') }}" class="btn btn-primary w-100 mt-4">Cetak Amplop</button>
                    </div>
                </div>
            </form>
        {% endif %}

    </div>

    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/js/bootstrap.bundle.min.js"></script>
    <script>
        // Otomatis submit formulir saat file dipilih
        document.getElementById('file').addEventListener('change', function() {
            if (this.files.length > 0) {
                document.getElementById('uploadForm').submit();
            }
        });
    </script>
</body>
</html>
