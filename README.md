# Module Độc Lập: Tổng Hợp Quá Hạn (DATA TỔNG & 4 Poster)

Nhánh độc lập trích xuất riêng module **Tổng hợp danh sách quá hạn** (Vụ án, Tạm giữ, Tạm giam, Nguồn tin), đối chiếu File Giải trình, xuất `DATA_TONG.xlsx`, xuất riêng từng đơn vị và kết xuất Poster PNG.

## Clone riêng nhánh này
```bash
git clone -b module/tong-hop-qua-han --single-branch https://github.com/Khoa-VKS/thf.git
```

## Cài đặt & Chạy
```bash
pip install -r requirements.txt
python run_tong_hop_qua_han.py
```

## Chạy Unit Test
```bash
python -m unittest tests/test_overdue_aggregator.py
```
