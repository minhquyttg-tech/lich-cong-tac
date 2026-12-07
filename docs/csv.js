(() => {
  const COT = [
    "id",
    "ngay",
    "buoi",
    "gio",
    "noi_dung",
    "thanh_phan",
    "dia_diem",
    "dinh_kem",
    "chu_so_huu"
  ];

  const UUID =
    /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

  let choNhap = [];

  /* KIỂM TRA THƯ VIỆN EXCEL */

  function kiemTraExcel() {
    if (!window.XLSX) {
      throw new Error(
        "Chưa tải được thư viện Excel. Kiểm tra mạng và dòng script SheetJS trong manage.html."
      );
    }
  }

  /* XUẤT TỆP EXCEL XLSX */

  function taiExcel(ten, cacLich) {
    kiemTraExcel();

    const dong = cacLich.map(x => [
      x.id,
      hienNgay(x.event_date),
      x.session,
      (x.event_time || "").slice(0, 5),
      x.content,
      x.participants,
      x.location,
      x.attachment_url,
      x.owner_id
    ]);

    const duLieu = [COT, ...dong].map(
      r => r.map(v => String(v ?? ""))
    );

    const trang = XLSX.utils.aoa_to_sheet(duLieu);

    // Giữ ngày, giờ và mã định danh dưới dạng văn bản.
    Object.keys(trang)
      .filter(k => !k.startsWith("!"))
      .forEach(k => {
        trang[k].z = "@";
      });

    // Độ rộng các cột trong Excel.
    trang["!cols"] = [
      38, 15, 10, 10, 60, 35, 30, 45, 38
    ].map(wch => ({wch}));

    trang["!autofilter"] = {
      ref: trang["!ref"]
    };

    const so = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      so,
      trang,
      "LichCongTac"
    );

    XLSX.writeFile(so, ten, {
      bookType: "xlsx",
      compression: true
    });
  }

  /* ĐỌC TRANG TÍNH ĐẦU TIÊN CỦA TỆP XLSX */

  function docExcel(boNho) {
    kiemTraExcel();

    const so = XLSX.read(boNho, {
      type: "array",
      cellDates: false
    });

    if (!so.SheetNames.length) {
      throw new Error(
        "Tệp Excel không có trang tính."
      );
    }

    const trang = so.Sheets[so.SheetNames[0]];

    const cacDong = XLSX.utils.sheet_to_json(
      trang,
      {
        header: 1,
        raw: true,
        defval: "",
        blankrows: false
      }
    );

    const date1904 = Boolean(
      so.Workbook?.WBProps?.date1904
    );

    return cacDong.map((r, i) =>
      r.map((v, j) => {
        // Chuyển ngày dạng số của Excel sang dd/mm/yyyy.
        if (
          i > 0 &&
          j === 1 &&
          typeof v === "number"
        ) {
          const d = XLSX.SSF.parse_date_code(
            v,
            {date1904}
          );

          if (!d) {
            throw new Error(
              `Dòng dữ liệu ${i}: ngày Excel không hợp lệ.`
            );
          }

          return (
            String(d.d).padStart(2, "0") + "/" +
            String(d.m).padStart(2, "0") + "/" +
            String(d.y).padStart(4, "0")
          );
        }

        // Chuyển giờ dạng số của Excel sang HH:MM.
        if (
          i > 0 &&
          j === 3 &&
          typeof v === "number"
        ) {
          if (
            !Number.isFinite(v) ||
            v < 0 ||
            v >= 1
          ) {
            throw new Error(
              `Dòng dữ liệu ${i}: giờ phải nằm trong một ngày.`
            );
          }

          const phut = Math.floor(
            v * 1440 + 0.0000001
          );

          return (
            String(Math.floor(phut / 60))
              .padStart(2, "0") +
            ":" +
            String(phut % 60).padStart(2, "0")
          );
        }

        return String(v ?? "");
      })
    );
  }

  /* ĐỌC CSV CŨ NẾU CẦN */

  function tachCSV(chu) {
    chu = chu.replace(/^\uFEFF/, "");

    chu = chu.replace(
      /^sep=[,;](?:\r\n|\n|\r)/i,
      ""
    );

    const dau = chu.split(/\r?\n/)[0];

    const ngan =
      dau.includes(";") && !dau.includes(",")
        ? ";"
        : ",";

    const ketQua = [];

    let dong = [];
    let o = "";
    let trongNgoac = false;
    let daDong = false;

    for (let i = 0; i < chu.length; i++) {
      const c = chu[i];

      if (trongNgoac) {
        if (c === '"') {
          if (chu[i + 1] === '"') {
            o += '"';
            i++;
          } else {
            trongNgoac = false;
            daDong = true;
          }
        } else {
          o += c;
        }

        continue;
      }

      if (c === '"') {
        if (o !== "" || daDong) {
          throw new Error(
            "CSV có dấu ngoặc kép sai vị trí."
          );
        }

        trongNgoac = true;
        continue;
      }

      if (c === ngan) {
        dong.push(o);
        o = "";
        daDong = false;
        continue;
      }

      if (c === "\r" || c === "\n") {
        if (c === "\r" && chu[i + 1] === "\n") {
          i++;
        }

        dong.push(o);

        if (dong.some(x => x !== "")) {
          ketQua.push(dong);
        }

        dong = [];
        o = "";
        daDong = false;

        continue;
      }

      if (daDong) {
        throw new Error(
          "CSV có ký tự sau dấu ngoặc kép đóng."
        );
      }

      o += c;
    }

    if (trongNgoac) {
      throw new Error(
        "CSV thiếu dấu ngoặc kép đóng."
      );
    }

    dong.push(o);

    if (dong.some(x => x !== "")) {
      ketQua.push(dong);
    }

    return ketQua;
  }

  /* KIỂM TRA NGÀY VÀ GIỜ */

  function docNgay(chu) {
    const p = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/
      .exec(chu.trim());

    if (!p) {
      throw new Error(
        "Ngày phải theo dạng dd/mm/yyyy, ví dụ 07/12/2026."
      );
    }

    const iso =
      p[3] + "-" +
      p[2].padStart(2, "0") + "-" +
      p[1].padStart(2, "0");

    const moc = Date.parse(
      iso + "T00:00:00Z"
    );

    if (
      !Number.isFinite(moc) ||
      new Date(moc).toISOString().slice(0, 10) !== iso ||
      iso < "1900-01-01" ||
      iso > "2100-12-31"
    ) {
      throw new Error(
        "Ngày không tồn tại hoặc nằm ngoài khoảng 1900–2100."
      );
    }

    return iso;
  }

  function docGio(chu) {
    if (!chu.trim()) {
      return null;
    }

    const p = /^(\d{1,2}):(\d{2})(?::00)?$/
      .exec(chu.trim());

    if (
      !p ||
      Number(p[1]) > 23 ||
      Number(p[2]) > 59
    ) {
      throw new Error(
        "Giờ phải có dạng HH:MM, ví dụ 14:00."
      );
    }

    return (
      p[1].padStart(2, "0") +
      ":" +
      p[2]
    );
  }

  function boBaoVe(chu) {
    return (
      /^'[\s\uFEFF]*[=+@-]/.test(chu) ||
      /^'[\t\r\n]/.test(chu)
    )
      ? chu.slice(1)
      : chu;
  }

  /* KIỂM TRA DỮ LIỆU VÀ QUYỀN SỞ HỮU */

  function chuyenDuLieu(dong, tuCSV = false) {
    const tieuDe = dong.shift();

    if (
      !tieuDe ||
      tieuDe.map(x => x.trim()).join("|") !==
        COT.join("|")
    ) {
      throw new Error(
        "Tên hoặc thứ tự cột chưa đúng. Hãy dùng tệp mẫu của website."
      );
    }

    if (!dong.length || dong.length > 500) {
      throw new Error(
        "Mỗi lần nhập từ 1 đến 500 công việc."
      );
    }

    const daCo = new Set();

    return dong.map((cacO, i) => {
      try {
        if (cacO.length !== COT.length) {
          throw new Error("Số cột không đúng.");
        }

        const v = tuCSV
          ? cacO.map(boBaoVe)
          : cacO;

        const lich = {
          id: v[0].trim() || crypto.randomUUID(),
          event_date: docNgay(v[1]),
          session: v[2].trim(),
          event_time: docGio(v[3]),
          content: v[4].trim(),
          participants: v[5],
          location: v[6],
          attachment_url: v[7].trim(),
          owner_id: v[8].trim() || nguoiDung.id
        };

        if (
          !UUID.test(lich.id) ||
          !UUID.test(lich.owner_id)
        ) {
          throw new Error(
            "ID hoặc mã người phụ trách không hợp lệ."
          );
        }

        if (daCo.has(lich.id)) {
          throw new Error(
            "ID bị lặp trong tệp."
          );
        }

        daCo.add(lich.id);

        if (
          !laAdmin() &&
          lich.owner_id !== nguoiDung.id
        ) {
          throw new Error(
            "Bạn chỉ được nhập lịch của mình."
          );
        }

        if (
          !danhBa.some(
            p => p.id === lich.owner_id
          )
        ) {
          throw new Error(
            "Người phụ trách không tồn tại."
          );
        }

        if (
          !["Sáng", "Chiều", "Tối"].includes(
            lich.session
          )
        ) {
          throw new Error(
            "Buổi phải là Sáng, Chiều hoặc Tối."
          );
        }

        if (
          !lich.content ||
          lich.content.length > 3000
        ) {
          throw new Error(
            "Nội dung bắt buộc và tối đa 3000 ký tự."
          );
        }

        if (
          lich.participants.length > 1500 ||
          lich.location.length > 1000 ||
          lich.attachment_url.length > 2000
        ) {
          throw new Error(
            "Thành phần, địa điểm hoặc đường dẫn quá dài."
          );
        }

        if (lich.attachment_url) {
          let u;

          try {
            u = new URL(lich.attachment_url);
          } catch {
            throw new Error(
              "Đường dẫn tài liệu không hợp lệ."
            );
          }

          if (
            u.protocol !== "https:" ||
            u.username ||
            u.password
          ) {
            throw new Error(
              "Tài liệu phải dùng đường dẫn HTTPS không chứa thông tin đăng nhập."
            );
          }
        }

        return lich;
      } catch (loi) {
        throw new Error(
          `Dòng dữ liệu ${i + 1}: ${loi.message}`
        );
      }
    });
  }

  /* TẢI MẪU EXCEL */

  $("tai-mau").onclick = () => {
    if (dangLuu) {
      return;
    }

    try {
      taiExcel(
        "mau-lich-cong-tac.xlsx",
        [{
          id: "",
          event_date:
            $("ngay-loc").value || homNay(),
          session: "Sáng",
          event_time: "07:30",
          content: "Ví dụ: Họp chuyên môn",
          participants: "Giáo viên",
          location: "Phòng họp",
          attachment_url: "",
          owner_id: laAdmin()
            ? $("nguoi-loc").value || nguoiDung.id
            : nguoiDung.id
        }]
      );
    } catch (loi) {
      baoLoi(loi);
    }
  };

  /* XUẤT EXCEL */

  $("xuat-csv").onclick = async () => {
    if (dangLuu) {
      return;
    }

    const ngay = $("ngay-loc").value;
    const chuSoHuu = $("nguoi-loc").value;

    if (!ngay) {
      thongBao(
        "Hãy chọn tuần cần xuất.",
        "loi"
      );

      return;
    }

    datTrangThaiLuu(true);

    try {
      const dauTuan = thuHai(ngay);
      const cuoiTuan = congNgay(dauTuan, 6);

      const cacLich = await docHet(() => {
        let q = db
          .from("events")
          .select("*")
          .gte("event_date", dauTuan)
          .lte("event_date", cuoiTuan)
          .order("event_date")
          .order("id");

        return chuSoHuu
          ? q.eq("owner_id", chuSoHuu)
          : q;
      });

      taiExcel(
        `lich-${hienNgay(dauTuan).replaceAll("/", "-")}.xlsx`,
        cacLich
      );

      thongBao(
        `Đã xuất ${cacLich.length} công việc.`,
        "thanh-cong"
      );
    } catch (loi) {
      baoLoi(loi);
    } finally {
      datTrangThaiLuu(false);
    }
  };

  /* CHỌN TỆP EXCEL HOẶC CSV */

  $("nhap-csv").onclick = () => {
    if (!dangLuu) {
      $("tep-csv").click();
    }
  };

  $("tep-csv").onchange = async suKien => {
    const tep = suKien.target.files[0];

    suKien.target.value = "";

    if (!tep || dangLuu) {
      return;
    }

    choNhap = [];
    datTrangThaiLuu(true);

    thongBao("Đang kiểm tra tệp dữ liệu…");

    try {
      if (tep.size > 2 * 1024 * 1024) {
        throw new Error(
          "Tệp nhập tối đa 2 MB."
        );
      }

      const laExcel = /\.xlsx$/i.test(tep.name);
      const laCSV = /\.csv$/i.test(tep.name);

      if (!laExcel && !laCSV) {
        throw new Error(
          "Chỉ hỗ trợ tệp .xlsx hoặc .csv."
        );
      }

      const boNho = await tep.arrayBuffer();

      let cacDong;

      if (laExcel) {
        cacDong = docExcel(boNho);
      } else {
        let chu;

        try {
          chu = new TextDecoder(
            "utf-8",
            {fatal: true}
          ).decode(boNho);
        } catch {
          throw new Error(
            "CSV phải dùng UTF-8. Bạn nên dùng tệp Excel mẫu mới của website."
          );
        }

        cacDong = tachCSV(chu);
      }

      const cacLich = chuyenDuLieu(
        cacDong,
        laCSV
      );

      const phienBan = new Map();

      for (
        let i = 0;
        i < cacLich.length;
        i += 100
      ) {
        const {data, error} = await db
          .from("events")
          .select("id,owner_id,updated_at")
          .in(
            "id",
            cacLich
              .slice(i, i + 100)
              .map(x => x.id)
          );

        if (error) {
          throw error;
        }

        data.forEach(
          x => phienBan.set(x.id, x)
        );
      }

      cacLich.forEach(x => {
        const cu = phienBan.get(x.id);

        if (
          cu &&
          !laAdmin() &&
          cu.owner_id !== nguoiDung.id
        ) {
          throw new Error(
            "Tệp chứa ID lịch của người khác."
          );
        }

        x.expected_updated_at =
          cu?.updated_at || null;
      });

      choNhap = cacLich;

      $("tom-tat-csv").textContent =
        `${cacLich.length} công việc hợp lệ: ` +
        `${phienBan.size} cập nhật, ` +
        `${cacLich.length - phienBan.size} tạo mới. ` +
        "Hiển thị tối đa 10 dòng dưới đây.";

      const bang = taoThe("table");
      const dau = taoThe("thead");
      const dong = taoThe("tr");
      const than = taoThe("tbody");

      [
        "Ngày",
        "Giờ",
        "Nội dung",
        "Phụ trách"
      ].forEach(x => {
        dong.append(taoThe("th", x));
      });

      dau.append(dong);
      bang.append(dau);

      cacLich.slice(0, 10).forEach(x => {
        const d = taoThe("tr");

        [
          hienNgay(x.event_date),
          x.event_time || "",
          x.content,
          tenNguoi(x.owner_id)
        ].forEach(v => {
          d.append(taoThe("td", v));
        });

        than.append(d);
      });

      bang.append(than);

      $("bang-csv").replaceChildren(bang);
      $("loi-csv").textContent = "";

      $("xem-truoc-csv").showModal();

      thongBao(
        "Hãy kiểm tra bản xem trước trước khi xác nhận nhập."
      );
    } catch (loi) {
      choNhap = [];
      baoLoi(loi);
    } finally {
      datTrangThaiLuu(false);
    }
  };

  /* HỦY BẢN XEM TRƯỚC */

  $("huy-nhap").onclick = () => {
    if (!dangLuu) {
      $("xem-truoc-csv").close();
    }
  };

  $("xem-truoc-csv").addEventListener(
    "cancel",
    e => {
      if (dangLuu) {
        e.preventDefault();
      }
    }
  );

  $("xem-truoc-csv").addEventListener(
    "close",
    () => {
      choNhap = [];
    }
  );

  /* XÁC NHẬN NHẬP */

  $("xac-nhan-nhap").onclick = async () => {
    if (dangLuu || !choNhap.length) {
      return;
    }

    datTrangThaiLuu(true);

    $("loi-csv").textContent =
      "Đang nhập dữ liệu…";

    try {
      const ngayDau = choNhap[0].event_date;

      const {data, error} = await db.rpc(
        "import_events",
        {items: choNhap}
      );

      if (error) {
        throw error;
      }

      $("xem-truoc-csv").close();

      ganNgay("ngay-loc", ngayDau);

      $("nguoi-loc").value = "";

      lamMoiForm();

      await taiLich(
        `Đã nhập ${data} công việc.`
      );
    } catch (loi) {
      $("loi-csv").textContent =
        loi.message ||
        "Không nhập được dữ liệu.";
    } finally {
      datTrangThaiLuu(false);
    }
  };

  /* CẬP NHẬT TÊN CÁC NÚT */

  $("tai-mau").textContent = "Tải mẫu Excel";
  $("nhap-csv").textContent = "Nhập Excel / CSV";
  $("xuat-csv").textContent = "Xuất Excel";

  $("tep-csv").accept = ".xlsx,.csv";

  document
    .querySelectorAll("p.ghi-chu")
    .forEach(p => {
      if (
        p.textContent.includes("Xuất CSV theo")
      ) {
        p.textContent =
          "Xuất Excel theo tuần và người phụ trách đang chọn. " +
          "Ngày theo thứ tự ngày/tháng/năm.";
      }
    });
})();