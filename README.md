# AI Benchmark Analysis & Prediction (Data Visualization Mini Project)

วิเคราะห์เปรียบเทียบความคุ้มค่าของโมเดล AI (LLM) ระหว่างคะแนนความสามารถ (`overallScore`) และต้นทุน API (`USD / 1M tokens`) พร้อมสร้างโมเดล Regression เพื่อพยากรณ์คะแนนรวมและเปิดใช้งานผ่าน Interactive Dashboard บน Streamlit Cloud

- **แหล่งข้อมูล (Dataset):** [BenchLM Full Rankings](https://benchlm.ai/#full-rankings) (`ai_benchmark_raw.csv` — 50 โมเดล, 16 ผู้พัฒนา, 21 คอลัมน์ดิบ → 23 คอลัมน์หลังเตรียมข้อมูล)
- **Target User:** นักพัฒนา / ทีมวิศวกรซอฟต์แวร์ / องค์กรที่กำลังเลือกโมเดล AI (LLM) ให้คุ้มค่ากับงบประมาณ
- **Story Questions:**
  1. โมเดลไหนคุ้มค่าที่สุดเมื่อเทียบคะแนนความสามารถกับต้นทุน API (Pareto Frontier)
  2. ปัจจัยด้านความสามารถใดสัมพันธ์กับ `overallScore` มากที่สุด
  3. คะแนนและราคาของโมเดลแตกต่างกันอย่างไรตามผู้พัฒนา (`creator`) และประเภทโมเดล (`sourceType`)

## ผลการเปรียบเทียบโมเดล Regression (Train 80% / Test 20%)

| Model | MAE | RMSE | MAPE (%) | R² Score |
| :--- | ---: | ---: | ---: | ---: |
| **Linear Regression (Best)** | **1.6600** | **2.4619** | **2.4837** | **0.7288** |
| Random Forest Regressor | 1.9600 | 3.1139 | 2.8983 | 0.5662 |
| Gradient Boosting Regressor | 2.3612 | 3.4915 | 3.4837 | 0.4546 |

## Key Insights
- **ราคาแพงไม่เท่ากับฉลาดกว่า:** ค่าสหสัมพันธ์ระหว่าง `avg_price` กับ `overallScore` อยู่ที่ `0.004` (แทบไม่สัมพันธ์กัน)
- **คะแนนย่อยสัมพันธ์กับคะแนนรวมสูงมาก:** `instructionFollowing` (`0.984`), `math` (`0.979`), `agentic` (`0.971`), `reasoning` (`0.958`)
- **Proprietary vs Open Weight:** Proprietary คะแนนเฉลี่ยสูงกว่า (`75.38` vs `68.11`) แต่ราคาเฉลี่ยแพงกว่าเกือบ 9 เท่า (`$18.00` vs `$2.10`) โดยมี `DeepSeek V4.1 Flash 1214` (`78.8` @ `$0.75`) เป็นตัวเลือก Open Weight ที่คุ้มค่าที่สุดบนเส้น Pareto Frontier

## ไฟล์สำคัญในโปรเจกต์
- `app.py` — Interactive Dashboard (Streamlit + Plotly)
- `requirements.txt` — ไลบรารีสำหรับ Deploy (ล็อก `scikit-learn==1.10.0`)
- `AI_Benchmark_Analysis_Model.ipynb` — สมุดงาน Jupyter ครบ 5 ส่วนพร้อมผลรันและกราฟ
- `run_pipeline.py` — สคริปต์รัน Pipeline เตรียมข้อมูล สร้างกราฟ เทรนโมเดล และรัน Notebook
- `ai_benchmark_raw.csv` / `ai_benchmark_prepared.csv` — ชุดข้อมูลดิบและข้อมูลหลังเตรียม
- `model_comparison.csv` / `eval_predictions.csv` — ผลเปรียบเทียบ 3 โมเดลและผลทำนาย Test Set
- `saved_models/` — โมเดล `.pkl` ทั้ง 3 ตัว, `best_model.pkl` และ `best_model_info.pkl`
- `chart_*.png`, `storytelling_dashboard.png` — กราฟสำหรับสไลด์และโปสเตอร์
- `AI_Benchmark_Presentation.pptx` — สไลด์นำเสนอ 10 หน้า
- `AI_Benchmark_Poster_A3.pdf` / `AI_Benchmark_Poster_A3.png` — โปสเตอร์สรุป 1 หน้าขนาด A3
- `video_script_10min.txt` — สคริปต์บรรยายคลิปวิดีโอนำเสนอความยาว 10 นาที

## วิธีรัน Dashboard บนเครื่อง
```bash
pip install -r requirements.txt
streamlit run app.py
```

## วิธี Deploy บน Streamlit Cloud
1. ไปที่ [https://share.streamlit.io/](https://share.streamlit.io/) และล็อกอินด้วย GitHub
2. กด **Create app** → เลือก Repository `siriwat-kum-cmyk/Ai-benchmask` → Branch `main` → Main file path `app.py`
3. กด **Deploy!** และทดสอบเปิดลิงก์ในโหมด Incognito ก่อนส่งงาน
