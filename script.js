let chart;
let currentData = null;

// DOM이 로드된 후 이벤트 리스너 설정
document.addEventListener('DOMContentLoaded', function() {
    // 파일 업로드 처리
    document.getElementById('fileInput').addEventListener('change', handleFile);

    // 슬라이더 이벤트
    document.getElementById('pointSize').addEventListener('input', function() {
        document.getElementById('pointSizeValue').textContent = this.value;
        updateChart();
    });

    document.getElementById('opacity').addEventListener('input', function() {
        document.getElementById('opacityValue').textContent = this.value;
        updateChart();
    });

    // 축 선택 이벤트
    document.getElementById('xAxis').addEventListener('change', updateChart);
    document.getElementById('yAxis').addEventListener('change', updateChart);
});

function handleFile(event) {
    const file = event.target.files[0];
    if (!file) return;

    const fileInfo = document.getElementById('fileInfo');
    fileInfo.style.display = 'block';
    fileInfo.innerHTML = `📄 파일명: ${file.name}<br>📏 크기: ${(file.size / 1024).toFixed(1)} KB`;

    const reader = new FileReader();
    
    if (file.name.endsWith('.csv')) {
        reader.onload = function(e) {
            parseCSV(e.target.result);
        };
        reader.readAsText(file);
    } else if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
        reader.onload = function(e) {
            parseExcel(e.target.result);
        };
        reader.readAsArrayBuffer(file);
    }
}

function parseCSV(csvText) {
    const lines = csvText.trim().split('\n');
    const headers = lines[0].split(',').map(h => h.trim().replace(/"/g, ''));
    
    const data = [];
    for (let i = 1; i < lines.length; i++) {
        const values = lines[i].split(',').map(v => v.trim().replace(/"/g, ''));
        const row = {};
        headers.forEach((header, index) => {
            const value = values[index];
            row[header] = isNaN(value) ? value : parseFloat(value);
        });
        data.push(row);
    }
    
    processData(data, headers);
}

function parseExcel(arrayBuffer) {
    const workbook = XLSX.read(arrayBuffer, { type: 'array' });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const jsonData = XLSX.utils.sheet_to_json(worksheet);
    
    const headers = Object.keys(jsonData[0] || {});
    processData(jsonData, headers);
}

function processData(data, headers) {
    currentData = data;
    
    // 숫자형 컬럼만 필터링
    const numericHeaders = headers.filter(header => {
        return data.some(row => !isNaN(row[header]) && row[header] !== '');
    });

    updateAxisOptions(numericHeaders);
}

function updateAxisOptions(headers) {
    const xSelect = document.getElementById('xAxis');
    const ySelect = document.getElementById('yAxis');
    
    xSelect.innerHTML = '<option value="">변수를 선택하세요</option>';
    ySelect.innerHTML = '<option value="">변수를 선택하세요</option>';
    
    headers.forEach(header => {
        xSelect.innerHTML += `<option value="${header}">${header}</option>`;
        ySelect.innerHTML += `<option value="${header}">${header}</option>`;
    });
}

function updateChart() {
    const xVar = document.getElementById('xAxis').value;
    const yVar = document.getElementById('yAxis').value;
    
    if (!currentData || !xVar || !yVar) return;

    const validData = currentData.filter(row => 
        !isNaN(row[xVar]) && !isNaN(row[yVar]) && 
        row[xVar] !== '' && row[yVar] !== ''
    );

    const chartData = validData.map(row => ({
        x: parseFloat(row[xVar]),
        y: parseFloat(row[yVar])
    }));

    const pointSize = parseInt(document.getElementById('pointSize').value);
    const opacity = parseFloat(document.getElementById('opacity').value);

    const ctx = document.getElementById('scatterChart').getContext('2d');
    
    if (chart) {
        chart.destroy();
    }

    chart = new Chart(ctx, {
        type: 'scatter',
        data: {
            datasets: [{
                label: `${yVar} vs ${xVar}`,
                data: chartData,
                backgroundColor: `rgba(102, 126, 234, ${opacity})`,
                borderColor: 'rgba(102, 126, 234, 1)',
                borderWidth: 2,
                pointRadius: pointSize,
                pointHoverRadius: pointSize + 2
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                title: {
                    display: true,
                    text: `${yVar}와 ${xVar}의 산점도`,
                    font: {
                        size: 16,
                        weight: 'bold'
                    }
                },
                legend: {
                    display: true
                }
            },
            scales: {
                x: {
                    title: {
                        display: true,
                        text: xVar,
                        font: {
                            size: 14,
                            weight: 'bold'
                        }
                    },
                    grid: {
                        color: 'rgba(0,0,0,0.1)'
                    }
                },
                y: {
                    title: {
                        display: true,
                        text: yVar,
                        font: {
                            size: 14,
                            weight: 'bold'
                        }
                    },
                    grid: {
                        color: 'rgba(0,0,0,0.1)'
                    }
                }
            },
            interaction: {
                intersect: false,
                mode: 'point'
            }
        }
    });

    updateStatistics(chartData, xVar, yVar);
}

function updateStatistics(data, xVar, yVar) {
    if (data.length === 0) return;

    const xValues = data.map(d => d.x);
    const yValues = data.map(d => d.y);
    
    const xMean = xValues.reduce((a, b) => a + b, 0) / xValues.length;
    const yMean = yValues.reduce((a, b) => a + b, 0) / yValues.length;
    
    // 상관계수 계산
    const correlation = calculateCorrelation(xValues, yValues);
    
    document.getElementById('correlation').textContent = correlation.toFixed(3);
    document.getElementById('dataCount').textContent = data.length;
    document.getElementById('xMean').textContent = xMean.toFixed(2);
    document.getElementById('yMean').textContent = yMean.toFixed(2);
    
    document.getElementById('statsPanel').style.display = 'grid';
}

function calculateCorrelation(x, y) {
    const n = x.length;
    const xMean = x.reduce((a, b) => a + b, 0) / n;
    const yMean = y.reduce((a, b) => a + b, 0) / n;
    
    let numerator = 0;
    let xSumSq = 0;
    let ySumSq = 0;
    
    for (let i = 0; i < n; i++) {
        const xDiff = x[i] - xMean;
        const yDiff = y[i] - yMean;
        numerator += xDiff * yDiff;
        xSumSq += xDiff * xDiff;
        ySumSq += yDiff * yDiff;
    }
    
    const denominator = Math.sqrt(xSumSq * ySumSq);
    return denominator === 0 ? 0 : numerator / denominator;
}

function loadSampleData() {
    const sampleData = [
        { 수학점수: 85, 과학점수: 78, 공부시간: 6, 게임시간: 2 },
        { 수학점수: 92, 과학점수: 88, 공부시간: 8, 게임시간: 1 },
        { 수학점수: 76, 과학점수: 72, 공부시간: 4, 게임시간: 4 },
        { 수학점수: 88, 과학점수: 85, 공부시간: 7, 게임시간: 2 },
        { 수학점수: 72, 과학점수: 68, 공부시간: 3, 게임시간: 5 },
        { 수학점수: 95, 과학점수: 92, 공부시간: 9, 게임시간: 1 },
        { 수학점수: 68, 과학점수: 65, 공부시간: 2, 게임시간: 6 },
        { 수학점수: 81, 과학점수: 79, 공부시간: 5, 게임시간: 3 },
        { 수학점수: 90, 과학점수: 87, 공부시간: 8, 게임시간: 1 },
        { 수학점수: 74, 과학점수: 71, 공부시간: 4, 게임시간: 4 },
        { 수학점수: 87, 과학점수: 84, 공부시간: 7, 게임시간: 2 },
        { 수학점수: 79, 과학점수: 76, 공부시간: 5, 게임시간: 3 },
        { 수학점수: 93, 과학점수: 90, 공부시간: 9, 게임시간: 1 },
        { 수학점수: 70, 과학점수: 67, 공부시간: 3, 게임시간: 5 },
        { 수학점수: 84, 과학점수: 81, 공부시간: 6, 게임시간: 2 }
    ];
    
    currentData = sampleData;
    updateAxisOptions(['수학점수', '과학점수', '공부시간', '게임시간']);
    
    const fileInfo = document.getElementById('fileInfo');
    fileInfo.style.display = 'block';
    fileInfo.innerHTML = `🎯 샘플 데이터 로드됨<br>📊 15개 학생의 성적 데이터`;
    
    // 기본 축 설정
    document.getElementById('xAxis').value = '공부시간';
    document.getElementById('yAxis').value = '수학점수';
    updateChart();
}