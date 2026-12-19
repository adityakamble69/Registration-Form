(function () {
    "use strict";

    const form = document.getElementById("registration-form");
    const submitBtn = document.getElementById("submit-btn");
    const statusMessage = document.getElementById("status-message");
    const successPanel = document.getElementById("success-panel");
    const registrationIdEl = document.getElementById("registration-id");
    const successEmailEl = document.getElementById("success-email");
    const newRegistrationBtn = document.getElementById("new-registration-btn");
    const requestIdInput = document.getElementById("requestId");
    const loadingOverlay = document.getElementById("loading-overlay");

    function generateRequestId() {
        if (window.crypto && window.crypto.randomUUID) return window.crypto.randomUUID();
        return "req-" + Date.now() + "-" + Math.random().toString(36).slice(2, 10);
    }
    function setRequestId() { requestIdInput.value = generateRequestId(); }
    setRequestId();

    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    const mobileRegex = /^(\+91)?[6-9]\d{9}$/;
    const normalizePhone = (v) => v.replace(/[\s\-()]/g, "");

    function showError(name, msg) {
        const input = form.elements[name];
        const el = document.getElementById("error-" + name);
        if (input) input.setAttribute("aria-invalid", "true");
        if (el) el.textContent = msg;
    }
    function clearError(name) {
        const input = form.elements[name];
        const el = document.getElementById("error-" + name);
        if (input) input.removeAttribute("aria-invalid");
        if (el) el.textContent = "";
    }
    function clearAllErrors() {
        ["fullName", "email", "mobile", "whatsapp", "city", "college", "course", "branch",
            "academicYear", "skills", "referral", "message", "declaration"].forEach(clearError);
    }

    function validateForm() {
        clearAllErrors();
        let valid = true;
        const data = {};

        const fullName = form.fullName.value.trim();
        data.fullName = fullName;
        if (!fullName) { showError("fullName", "Full name is required."); valid = false; }
        else if (fullName.length < 2 || fullName.length > 100) {
            showError("fullName", "Full name must be between 2 and 100 characters."); valid = false;
        }

        const email = form.email.value.trim();
        data.email = email.toLowerCase();
        if (!email) { showError("email", "Email address is required."); valid = false; }
        else if (!emailRegex.test(email)) { showError("email", "Please enter a valid email address."); valid = false; }

        const mobile = normalizePhone(form.mobile.value.trim());
        data.mobile = mobile;
        if (!mobile) { showError("mobile", "Mobile number is required."); valid = false; }
        else if (!mobileRegex.test(mobile)) { showError("mobile", "Enter a valid Indian 10-digit mobile number (optional +91)."); valid = false; }

        const whatsapp = normalizePhone(form.whatsapp.value.trim());
        data.whatsapp = whatsapp;
        if (whatsapp && !mobileRegex.test(whatsapp)) {
            showError("whatsapp", "Enter a valid Indian 10-digit WhatsApp number (optional +91)."); valid = false;
        }

        const city = form.city.value.trim();
        data.city = city;
        if (!city) { showError("city", "City is required."); valid = false; }
        else if (city.length < 2 || city.length > 100) { showError("city", "City must be 2–100 characters."); valid = false; }

        const college = form.college.value.trim();
        data.college = college;
        if (!college) { showError("college", "College / university is required."); valid = false; }
        else if (college.length < 2 || college.length > 150) { showError("college", "College must be 2–150 characters."); valid = false; }

        const course = form.course.value.trim();
        data.course = course;
        if (!course) { showError("course", "Course / degree is required."); valid = false; }

        const branch = form.branch.value.trim();
        data.branch = branch;
        if (!branch) { showError("branch", "Branch / specialization is required."); valid = false; }

        const academicYear = form.academicYear.value;
        data.academicYear = academicYear;
        if (!academicYear) { showError("academicYear", "Please select your academic year."); valid = false; }

        const skills = form.skills.value.trim();
        data.skills = skills;
        if (skills.length > 300) { showError("skills", "Skills must be 300 characters or fewer."); valid = false; }

        data.referral = form.referral.value;

        const message = form.message.value.trim();
        data.message = message;
        if (message.length > 1000) { showError("message", "Message must be 1,000 characters or fewer."); valid = false; }

        const declaration = form.declaration.checked;
        data.declaration = declaration;
        if (!declaration) { showError("declaration", "You must confirm the declaration to proceed."); valid = false; }

        return { valid, data };
    }

    function showLoading() {
        loadingOverlay.classList.remove("hidden");
        document.body.style.overflow = "hidden";
        submitBtn.disabled = true;
        submitBtn.querySelector(".btn-text").textContent = "Registering…";
        form.setAttribute("aria-busy", "true");
    }
    function hideLoading() {
        loadingOverlay.classList.add("hidden");
        document.body.style.overflow = "";
        submitBtn.disabled = false;
        submitBtn.querySelector(".btn-text").textContent = "Register now";
        form.setAttribute("aria-busy", "false");
    }

    function showStatus(msg, type) {
        statusMessage.textContent = msg;
        statusMessage.className = "status" + (type ? " " + type : "");
    }

    function showSuccess(id, email) {
        hideLoading();
        form.classList.add("hidden");
        successPanel.classList.remove("hidden");
        registrationIdEl.textContent = id;
        successEmailEl.textContent = email || "your email address";
        showStatus("", "");
        successPanel.scrollIntoView({ behavior: "smooth", block: "center" });
    }

    function resetForNew() {
        form.reset();
        clearAllErrors();
        setRequestId();
        form.classList.remove("hidden");
        successPanel.classList.add("hidden");
        showStatus("", "");
        hideLoading();
    }

    async function handleSubmit(e) {
        e.preventDefault();
        const { valid, data } = validateForm();
        if (!valid) {
            showStatus("Please correct the errors above and try again.", "error");
            const firstInvalid = form.querySelector('[aria-invalid="true"]');
            if (firstInvalid) firstInvalid.focus();
            return;
        }

        showLoading();
        showStatus("", "");

        const payload = {
            requestId: requestIdInput.value,
            fullName: data.fullName,
            email: data.email,
            mobile: data.mobile,
            whatsapp: data.whatsapp,
            city: data.city,
            college: data.college,
            course: data.course,
            branch: data.branch,
            academicYear: data.academicYear,
            skills: data.skills,
            referral: data.referral,
            message: data.message,
            declaration: data.declaration
        };

        try {
            const res = await fetch("/api/register", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(payload)
            });

            let result = null;
            try { result = await res.json(); } catch (err) { result = null; }

            if (res.ok && result && result.ok === true) {
                showSuccess(result.registrationId || "Generated", data.email);
                return;
            }

            hideLoading();
            const code = result && result.code;
            const msg = (result && result.message) || "Registration failed. Please try again.";

            if (code === "DUPLICATE_EMAIL") {
                showError("email", msg || "This email is already registered.");
                showStatus(msg, "error");
            } else if (code === "RATE_LIMITED") {
                showStatus(msg || "Too many attempts. Please wait and try again.", "error");
            } else {
                showStatus(msg, "error");
            }
        } catch (err) {
            hideLoading();
            showStatus("Network error. Your request may not have completed. Please check your connection and click Register now to retry safely.", "error");
        }
    }

    ["fullName", "email", "mobile", "whatsapp", "city", "college", "course", "branch",
        "academicYear", "skills", "referral", "message", "declaration"].forEach((name) => {
            const el = form.elements[name];
            if (!el) return;
            const evt = el.type === "checkbox" || el.tagName === "SELECT" ? "change" : "input";
            el.addEventListener(evt, () => clearError(name));
        });

    form.addEventListener("submit", handleSubmit);
    newRegistrationBtn.addEventListener("click", resetForNew);
})();