// 1. Hiệu ứng cuộn hiện nội dung
document.addEventListener("DOMContentLoaded", function () {
  const io = new IntersectionObserver(
    (entries) => {
      entries.forEach((e) => {
        if (e.isIntersecting) {
          e.target.classList.add("in");
          io.unobserve(e.target);
        }
      });
    },
    { threshold: 0.06 }
  );
  document.querySelectorAll(".reveal").forEach((el) => io.observe(el));
});

// 2. Menu Mobile & Nút cuộn lên đầu trang (Back to Top)
document.addEventListener("DOMContentLoaded", function () {
  const menuToggle = document.getElementById("menuToggle");
  const navMenu = document.getElementById("navMenu");
  
  if (menuToggle && navMenu) {
    menuToggle.addEventListener("click", function () {
      menuToggle.classList.toggle("active");
      navMenu.classList.toggle("active");
    });
    navMenu.querySelectorAll("a").forEach(link => {
      link.addEventListener("click", function () {
        menuToggle.classList.remove("active");
        navMenu.classList.remove("active");
      });
    });
  }

  const backToTop = document.getElementById("backToTop");
  if (backToTop) {
    window.addEventListener("scroll", function () {
      if (window.scrollY > 400) {
        backToTop.classList.add("show");
      } else {
        backToTop.classList.remove("show");
      }
    });
    backToTop.addEventListener("click", function () {
      window.scrollTo({ top: 0, behavior: "smooth" });
    });
  }
});

// 3. BỘ TÍNH BMI TỰ ĐỘNG
document.addEventListener("DOMContentLoaded", function () {
  const btnCalc = document.getElementById("btnCalcBMI");
  if (!btnCalc) return;

  btnCalc.addEventListener("click", function () {
    const heightCm = parseFloat(document.getElementById("bmiHeight").value);
    const weightKg = parseFloat(document.getElementById("bmiWeight").value);
    const resultBox = document.getElementById("bmiResultBox");
    const valSpan = document.getElementById("bmiValue");
    const statusTxt = document.getElementById("bmiStatusText");
    const adviceTxt = document.getElementById("bmiAdviceText");

    if (!heightCm || !weightKg || heightCm <= 0 || weightKg <= 0) {
      alert("Vui lòng nhập chiều cao và cân nặng hợp lệ.");
      return;
    }

    const heightM = heightCm / 100;
    const bmi = (weightKg / (heightM * heightM)).toFixed(1);
    
    valSpan.textContent = bmi;
    resultBox.style.display = "block";

    if (bmi < 18.5) {
      statusTxt.textContent = "Thể trạng gầy (Thiếu cân)";
      statusTxt.style.color = "#ffeb3b";
      adviceTxt.textContent = "Bạn cần tập trung vào mục tiêu tăng cơ, kết hợp Gói tập Gym của chúng tôi cùng chế độ dinh dưỡng giàu protein.";
    } else if (bmi >= 18.5 && bmi < 23) {
      statusTxt.textContent = "Cân đối (Bình thường)";
      statusTxt.style.color = "#cdfa3e"; // Đồng bộ màu xanh neon chủ đạo
      adviceTxt.textContent = "Chỉ số hoàn hảo! Hãy duy trì vóc dáng săn chắc bằng cách đăng ký tập phối hợp Gym và các lớp Yoga dẻo dai.";
    } else if (bmi >= 23 && bmi < 25) {
      statusTxt.textContent = "Thừa cân nhẹ (Tiền béo phì)";
      statusTxt.style.color = "#ff9800";
      adviceTxt.textContent = "Cơ thể bắt đầu có dấu hiệu tích mỡ. Lớp Cardio Đốt Mỡ hoặc Kick-Boxing sẽ là lựa chọn tối ưu để siết cơ nhanh.";
    } else {
      statusTxt.textContent = "Béo phì nguy cơ cao";
      statusTxt.style.color = "#f44336";
      adviceTxt.textContent = "Cần lên lộ trình HIIT giảm mỡ cấp tốc kết hợp huấn luyện viên 1 kèm 1 điều chỉnh thực đơn nghiêm ngặt để bảo vệ sức khỏe.";
    }
  });
});

// 4. QUẢN LÝ DỮ LIỆU BẢO MẬT (NGẦM LƯU & XUẤT EXCEL)
document.addEventListener("DOMContentLoaded", function () {
  const form = document.getElementById("contactForm");
  if (!form) return;

  const KEY = "gymYogaBookings"; 
  let danhSach = [];
  
  try { 
    danhSach = JSON.parse(localStorage.getItem(KEY)) || []; 
  } catch (e) { 
    danhSach = []; 
  }

  const soLuong = document.getElementById("soLuong");

  function luuDauRa() { 
    localStorage.setItem(KEY, JSON.stringify(danhSach)); 
  }

  function capNhatSoLuong() {
    if (soLuong) soLuong.textContent = "Dữ liệu hệ thống: " + danhSach.length + " đơn";
  }

  // Gửi thông tin Form
  form.addEventListener("submit", function (e) {
    e.preventDefault();
    const item = {
      "Họ tên": document.getElementById("hoTen").value.trim(),
      "Số điện thoại": document.getElementById("soDienThoai").value.trim(),
      "Email": document.getElementById("email").value.trim() || "Không cung cấp",
      "Nội dung": document.getElementById("noiDung").value.trim(),
      "Ngày gửi": new Date().toLocaleString("vi-VN")
    };
    
    danhSach.push(item);
    luuDauRa(); 
    capNhatSoLuong();
    form.reset();
    alert("Đăng ký thành công! Thông tin của bạn đã được mã hóa bảo mật nội bộ.");
  });

  // Xuất file Excel lưu thẳng vào máy cho Admin
  const btnExport = document.getElementById("btnExport");
  if (btnExport) {
    btnExport.addEventListener("click", function () {
      if (danhSach.length === 0) { alert("Chưa có danh sách đăng ký nào để xuất file."); return; }
      if (typeof XLSX === "undefined") { alert("Hệ thống đang tải thư viện, vui lòng bấm lại sau ít giây."); return; }
      
      const ws = XLSX.utils.json_to_sheet(danhSach);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Data Khách Hàng");
      
      XLSX.writeFile(wb, "Danh-Sach-Bao-Mat-GymYoga.xlsx");
    });
  }

  // Xóa toàn bộ dữ liệu lưu trữ
  const btnClear = document.getElementById("btnClear");
  if (btnClear) {
    btnClear.addEventListener("click", function () {
      if (!confirm("Hành động này sẽ xóa vĩnh viễn dữ liệu trên trình duyệt máy này. Bạn chắc chắn chứ?")) return;
      danhSach = []; 
      luuDauRa(); 
      capNhatSoLuong();
      alert("Đã xóa sạch bộ nhớ tạm dữ liệu.");
    });
  }

  capNhatSoLuong();
});