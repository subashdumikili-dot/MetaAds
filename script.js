document.title = 'Karnan Pattu Centre | Free Saree Appraisal';
const menuButton = document.querySelector('.menu-btn');
const navigation = document.getElementById('nav');
if (menuButton && navigation) {
  menuButton.addEventListener('click', () => {
    const isOpen = menuButton.getAttribute('aria-expanded') !== 'true';
    menuButton.setAttribute('aria-expanded', String(isOpen));
    menuButton.setAttribute('aria-label', isOpen ? 'Close menu' : 'Open menu');
    navigation.classList.toggle('open', isOpen);
  });

  navigation.addEventListener('click', event => {
    if (event.target.closest('a')) {
      menuButton.setAttribute('aria-expanded', 'false');
      menuButton.setAttribute('aria-label', 'Open menu');
      navigation.classList.remove('open');
    }
  });

  document.addEventListener('keydown', event => {
    if (event.key === 'Escape') {
      menuButton.setAttribute('aria-expanded', 'false');
      menuButton.setAttribute('aria-label', 'Open menu');
      navigation.classList.remove('open');
    }
  });
}


const scriptURL = "https://script.google.com/macros/s/AKfycbwWWDEQHhLH-W0lHTOH8JRPx07ih4HIU12VnKEuSGdSpYhvz3Vim2YjcQy-SbmBAzM-/exec";

const form = document.getElementById("appraisal-form");

if (form) {
  const submitBtn = form.querySelector(".submit-btn");
  const mobileInput = document.getElementById("mobile");
  const toast = document.getElementById("toast");
  let toastTimer;

  const showToast = (message) => {
    if (!toast) {
      alert(message);
      return;
    }

    toast.textContent = message;
    toast.classList.add("show");
    window.clearTimeout(toastTimer);
    toastTimer = window.setTimeout(() => toast.classList.remove("show"), 4000);
  };

  mobileInput.addEventListener("input", () => {
    mobileInput.value = mobileInput.value.replace(/\D/g, "").slice(0, 10);
  });

  form.addEventListener("submit", async function (e) {
    e.preventDefault();

    if (!form.reportValidity()) return;

    const name = document.getElementById("full-name").value.trim();
    const mobile = document.getElementById("mobile").value.trim();
    const locality = document.getElementById("locality").value.trim();
    const weave = document.getElementById("weave").value;
    const message = document.getElementById("message").value.trim();

    if (!/^[0-9]{10}$/.test(mobile)) {
      showToast("Please enter a valid 10-digit mobile number.");
      return;
    }

    const data = {
      name,
      mobile,
      locality,
      weave,
      message
    };

    submitBtn.disabled = true;
    submitBtn.textContent = "SUBMITTING...";

    try {
      await fetch(scriptURL, {
        method: "POST",
        mode: "no-cors",
        headers: {
          "Content-Type": "text/plain;charset=utf-8"
        },
        body: JSON.stringify(data)
      });

      showToast("Thank you! We’ve received your enquiry. Our team will contact you soon.");
      form.reset();

    } catch (error) {
      console.error(error);
      showToast("Unable to submit. Please try again.");
    } finally {
      submitBtn.disabled = false;
      submitBtn.textContent = "SUBMIT ENQUIRY FOR VALUATION";
    }
  });
}



const SPREADSHEET_ID = "13Wuxd2cAXs2CEBgaynsC33fl0cDZDZ7P6ZfavQMb9tE";

function doGet() {
  return ContentService.createTextOutput(
    "Karnan Pattu Centre connection is active!"
  );
}

function doPost(e) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName("Sheet1");

    if (!sheet) {
      throw new Error("Sheet1 not found");
    }

    const data = JSON.parse(e.postData.contents);

    const headers = [
      "Submission Date",
      "Customer Name",
      "Mobile Number",
      "Customer Location",
      "Saree Category",
      "Message"
    ];

    sheet.getRange(1, 1, 1, 6).setValues([headers]);

    sheet.appendRow([
      new Date(),
      data.name || "",
      data.mobile || "",
      data.locality || "",
      data.weave || "",
      data.message || ""
    ]);

    SpreadsheetApp.flush();

    return ContentService.createTextOutput("SUCCESS");

  } catch (error) {
    console.error(error);
    return ContentService.createTextOutput("ERROR: " + error.message);
  }
}


