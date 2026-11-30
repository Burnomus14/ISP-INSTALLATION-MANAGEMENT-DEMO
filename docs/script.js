"use strict";

const stageLinks = Array.from(document.querySelectorAll(".stage-nav a"));
const stages = stageLinks
  .map((link) => document.querySelector(link.getAttribute("href")))
  .filter(Boolean);

if ("IntersectionObserver" in window) {
  const stageObserver = new IntersectionObserver(
    (entries) => {
      const visibleStages = entries
        .filter((entry) => entry.isIntersecting)
        .sort((a, b) => a.boundingClientRect.top - b.boundingClientRect.top);

      if (visibleStages.length === 0) {
        return;
      }

      const currentStageId = visibleStages[0].target.id;
      stageLinks.forEach((link) => {
        if (link.hash === `#${currentStageId}`) {
          link.setAttribute("aria-current", "location");
        } else {
          link.removeAttribute("aria-current");
        }
      });
    },
    { rootMargin: "-18% 0px -68% 0px" }
  );

  stages.forEach((stage) => stageObserver.observe(stage));
}

const themeToggle = document.getElementById("themeToggle");
const themeMenu = document.getElementById("themeMenu");
const themeSettings = document.querySelector(".theme-settings");
const themeOptions = Array.from(document.querySelectorAll("[data-theme-option]"));
const themeColor = document.querySelector('meta[name="theme-color"]');
const themePreference = window.matchMedia("(prefers-color-scheme: dark)");
const themeStorageKey = "fastwifi-demo-theme";
const themeNames = { light: "Light", dark: "Dark", amoled: "AMOLED" };
const themeValues = ["light", "dark", "amoled"];
let savedTheme = null;

try {
  const storedTheme = window.localStorage.getItem(themeStorageKey);
  if (themeValues.includes(storedTheme)) {
    savedTheme = storedTheme;
  }
} catch (error) {
  console.warn("Theme preference could not be read from local storage.", error);
}

function applyTheme(theme) {
  document.documentElement.dataset.theme = theme === "light" ? "light" : "dark";
  document.documentElement.dataset.themeMode = theme;
  if (themeToggle) {
    themeToggle.setAttribute(
      "aria-label",
      `Open appearance settings. Current theme: ${themeNames[theme]}`
    );
    themeOptions.forEach((option) => {
      const selected = option.dataset.themeOption === theme;
      option.setAttribute("aria-checked", String(selected));
      option.tabIndex = selected ? 0 : -1;
    });
  }
  if (themeColor) {
    const colors = { light: "#f5f7fb", dark: "#101722", amoled: "#000000" };
    themeColor.setAttribute("content", colors[theme]);
  }
}

function setThemeMenuOpen(isOpen, restoreFocus = false) {
  if (!themeMenu || !themeToggle) return;
  themeMenu.hidden = !isOpen;
  themeToggle.setAttribute("aria-expanded", String(isOpen));
  if (isOpen) {
    const selectedOption = themeOptions.find(
      (option) => option.getAttribute("aria-checked") === "true"
    );
    selectedOption?.focus();
  } else if (restoreFocus) {
    themeToggle.focus();
  }
}

function selectTheme(theme) {
  if (!themeValues.includes(theme)) return;
  savedTheme = theme;
  applyTheme(theme);
  try {
    window.localStorage.setItem(themeStorageKey, theme);
  } catch (error) {
    console.warn("Theme preference could not be saved.", error);
  }
}

applyTheme(savedTheme || (themePreference.matches ? "dark" : "light"));

if (themeToggle && themeMenu) {
  themeToggle.addEventListener("click", () => {
    setThemeMenuOpen(themeMenu.hidden);
  });

  themeOptions.forEach((option, index) => {
    option.addEventListener("click", () => selectTheme(option.dataset.themeOption));
    option.addEventListener("keydown", (event) => {
      let nextIndex = index;
      if (event.key === "ArrowRight" || event.key === "ArrowDown") {
        nextIndex = (index + 1) % themeOptions.length;
      } else if (event.key === "ArrowLeft" || event.key === "ArrowUp") {
        nextIndex = (index - 1 + themeOptions.length) % themeOptions.length;
      } else if (event.key === "Home") {
        nextIndex = 0;
      } else if (event.key === "End") {
        nextIndex = themeOptions.length - 1;
      } else {
        return;
      }

      event.preventDefault();
      const nextOption = themeOptions[nextIndex];
      selectTheme(nextOption.dataset.themeOption);
      nextOption.focus();
    });
  });

  document.addEventListener("pointerdown", (event) => {
    if (!themeSettings.contains(event.target)) setThemeMenuOpen(false);
  });

  document.addEventListener("focusin", (event) => {
    if (!themeMenu.hidden && !themeSettings.contains(event.target)) {
      setThemeMenuOpen(false);
    }
  });

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !themeMenu.hidden) {
      event.preventDefault();
      setThemeMenuOpen(false, true);
    }
  });
}

themePreference.addEventListener?.("change", (event) => {
  if (!savedTheme) applyTheme(event.matches ? "dark" : "light");
});

const journeys = {
  customer: {
    label: "CUSTOMER JOURNEY",
    tab: "role-customer",
    steps: [
      {
        title: "Start with a service request",
        description:
          "The customer enters the service location, preferred package, and survey readiness in the application form.",
        callout:
          "Choosing “No” records an inquiry; it does not start the verification flow.",
        screenTitle: "APPLICATION FORM · DEMO",
        caption: "A fictional form preview. No information is submitted.",
        screen: `
          <div class="mock-topbar">
            <span class="mock-brand"><span class="mock-brand-mark">FW</span> FastWiFi</span>
            <span class="mock-toolbar"><span class="mock-toolbar-pill">Application form</span> ⋯</span>
          </div>
          <div class="mock-content">
            <div class="mock-form-card">
              <div class="mock-form-heading">
                <span class="mock-brand-mark">FW</span>
                <span><strong>Home internet application</strong><small>Fictional demo form · Step 1 of 2</small></span>
              </div>
              <h4 class="mock-title">Where should we connect you?</h4>
              <p class="mock-subtitle">Tell us a little about the service location and package you prefer.</p>
              <div class="mock-field-grid">
                <div class="mock-field"><label>Full name</label><div class="mock-input">Sample Customer 01</div></div>
                <div class="mock-field"><label>Phone number</label><div class="mock-input">0000000000 · demo</div></div>
                <div class="mock-field"><label>County</label><div class="mock-input">Demo County</div></div>
                <div class="mock-field"><label>Town</label><div class="mock-input">Demo Town</div></div>
                <div class="mock-field"><label>Location / landmark</label><div class="mock-input">Sample Ward · Demo Landmark</div></div>
                <div class="mock-field"><label>Preferred package</label><div class="mock-input">Demo 50 Mbps ▾</div></div>
              </div>
              <div class="mock-choice-row"><span class="mock-choice selected"><i class="mock-radio"></i> Ready for survey within 24 hours</span><span class="mock-choice"><i class="mock-radio"></i> Just enquiring</span></div>
              <span class="mock-primary-button">Continue <span aria-hidden="true">→</span></span>
              <div class="mock-safe-note">Example only. This preview does not collect or send customer information.</div>
            </div>
          </div>`
      },
      {
        title: "Get a tracking ID",
        description:
          "A survey-ready submission is saved to the Applications sheet, receives a unique Application ID, and is marked Pending Verification.",
        callout:
          "The ID follows the same application row through verification, approval, dispatch, and completion.",
        screenTitle: "APPLICATION RECEIVED · DEMO",
        caption: "The ID and row status mirror the Apps Script submission flow.",
        screen: `
          <div class="mock-topbar"><span class="mock-brand"><span class="mock-brand-mark">FW</span> FastWiFi</span><span class="mock-toolbar">Application confirmation</span></div>
          <div class="mock-content">
            <div class="mock-success-card">
              <span class="mock-success-icon" aria-hidden="true">✓</span>
              <h3 class="mock-title">Your request is in</h3>
              <p class="mock-subtitle">We sent a verification link to the address on your demo application.</p>
              <span class="mock-tracking-id">INS-2099-0002</span>
              <p class="mock-subtitle" style="margin-top:8px">DEMO APPLICATION ID · KEEP THIS FOR REFERENCE</p>
              <div class="mock-status">Pending Verification</div>
              <div class="mock-safe-note">This synthetic example is not a real service request.</div>
            </div>
          </div>`
      },
      {
        title: "Confirm your email",
        description:
          "The customer follows the email link. The verification form submits the tracking ID so the system can find and update the matching application.",
        callout:
          "Inquiry-only submissions do not receive this survey-verification handoff.",
        screenTitle: "VERIFICATION EMAIL · DEMO",
        caption: "A recreated email preview using a reserved .invalid example address.",
        screen: `
          <div class="mock-topbar"><span class="mock-brand"><span class="mock-brand-mark">FW</span> Mail preview</span><span class="mock-toolbar"><span class="mock-toolbar-pill">Inbox</span> ◌</span></div>
          <div class="mock-content">
            <div class="mock-email">
              <div class="mock-email-meta"><span>To: customer02@example.invalid</span><span>DEMO</span></div>
              <div class="mock-email-body">
                <strong>Action required: verify your application</strong>
                <p>Hello Sample Customer 02,</p>
                <p>Thank you for applying to FastWiFi. Your tracking ID is <strong>INS-2099-0002</strong>.</p>
                <p>Confirm your email to submit your application for the team to review.</p>
                <span class="mock-primary-button">Verify my application</span>
                <p>This button is an illustration only; it does not open a live form.</p>
                <strong>FastWiFi Support Team</strong>
              </div>
            </div>
          </div>`
      }
    ]
  },
  admin: {
    label: "ADMIN JOURNEY",
    tab: "role-admin",
    steps: [
      {
        title: "Open the incoming queue",
        description:
          "Verified applicants appear in the Applications record. The admin checks their status and uses the Application ID to keep every handoff connected.",
        callout:
          "A form submission is not proof of service availability. Verify the customer before recording an approval.",
        screenTitle: "APPLICATIONS QUEUE · DEMO",
        caption: "Table columns and statuses are based on the project’s Applications sheet.",
        screen: `
          <div class="mock-appbar"><span class="mock-brand"><span class="mock-brand-mark">FW</span><span class="mock-appbar-title">FastWiFi Operations</span></span><span class="mock-search">⌕ Search applications</span></div>
          <div class="mock-admin-nav"><span class="active">Applications</span><span>Technicians</span><span>Dashboard</span></div>
          <div class="mock-sheet-title"><span>Application records <span class="mock-status blue">3 DEMO ROWS</span></span><span class="mock-toolbar-pill">Filter ▾</span></div>
          <table class="mock-sheet-table"><thead><tr><th>Application ID</th><th>Customer</th><th>Town</th><th>Status</th><th>Approval</th></tr></thead><tbody>
            <tr><td>INS-2099-0001</td><td>Sample Customer 01</td><td>Demo Town</td><td><span class="mock-status">Inquiry Only</span></td><td>—</td></tr>
            <tr><td>INS-2099-0002</td><td>Sample Customer 02</td><td>Demo Town</td><td><span class="mock-status green">Verified</span></td><td>Pending</td></tr>
            <tr><td>INS-2099-0003</td><td>Sample Customer 03</td><td>Demo Town</td><td><span class="mock-status green">Verified</span></td><td><span class="mock-status blue">Approved</span></td></tr>
          </tbody></table>
          <div class="mock-safe-note" style="margin:0 12px 12px">The admin reviews the verified request before making a decision.</div>`
      },
      {
        title: "Review before deciding",
        description:
          "The administrator calls to confirm the mobile number, checks that the application is verified, and records an approval decision.",
        callout:
          "The verification-before-approval rule is a go-live check. Staff must enforce it until the automated guard is added.",
        screenTitle: "APPLICATION REVIEW · DEMO",
        caption: "All customer and contact details in this recreated screen are fictional.",
        screen: `
          <div class="mock-appbar"><span class="mock-appbar-title">‹ Applications / INS-2099-0002</span><span class="mock-status green">VERIFIED</span></div>
          <div class="mock-review-grid">
            <div class="mock-detail-card"><h4>Customer request · fictional</h4>
              <div class="mock-detail-row"><span>Application ID</span><strong>INS-2099-0002</strong></div>
              <div class="mock-detail-row"><span>Customer</span><strong>Sample Customer 02</strong></div>
              <div class="mock-detail-row"><span>Phone</span><strong>0000000000 · demo</strong></div>
              <div class="mock-detail-row"><span>Location</span><strong>Demo Town</strong></div>
              <div class="mock-detail-row"><span>Package</span><strong>Demo 50 Mbps</strong></div>
              <div class="mock-detail-row"><span>Survey readiness</span><strong>Within 24 hours</strong></div>
            </div>
            <div class="mock-decision-card"><h4>Administrator decision</h4>
              <div class="mock-detail-row"><span>Verification</span><strong>Confirmed ✓</strong></div>
              <div class="mock-detail-row"><span>Approval</span><strong>Pending</strong></div>
              <div class="mock-note">Confirm availability with the customer before approving.</div>
              <span class="mock-primary-button">Approve demo request</span>
              <span class="mock-outline-button">Reject with reason</span>
            </div>
          </div>`
      },
      {
        title: "Agree a slot and assign a technician",
        description:
          "After approval, the admin confirms a date and time with the customer, then assigns an active technician before scheduling or dispatch.",
        callout:
          "Do not schedule without all three: approved request, agreed time, and assigned technician.",
        screenTitle: "SCHEDULING · DEMO",
        caption: "A conceptual scheduling view based on installation and technician fields in the sheet.",
        screen: `
          <div class="mock-appbar"><span class="mock-appbar-title">‹ INS-2099-0002 / Schedule installation</span><span class="mock-status blue">APPROVED</span></div>
          <div class="mock-content">
            <h3 class="mock-title">Confirm the installation plan</h3>
            <p class="mock-subtitle">Agree the time with the customer, then assign an active technician.</p>
            <div class="mock-schedule">
              <div class="mock-schedule-card"><h4>Customer agreement</h4>
                <div class="mock-detail-row"><span>Location</span><strong>Demo Town</strong></div>
                <div class="mock-field"><label>Agreed date</label><div class="mock-input">20 Jan 2099</div></div>
                <div class="mock-field"><label>Agreed time</label><div class="mock-input">09:00 – 11:00</div></div>
              </div>
              <div class="mock-schedule-card"><h4>Dispatch assignment</h4>
                <div class="mock-field"><label>Active technician</label><div class="mock-input">Demo Technician ▾</div></div>
                <div class="mock-field"><label>Package</label><div class="mock-input">Demo 50 Mbps</div></div>
                <span class="mock-status green">Details ready to send</span>
              </div>
              <div class="mock-schedule-footer"><span>✓ Approval + customer agreement + technician</span><strong>READY</strong></div>
            </div>
          </div>`
      },
      {
        title: "Monitor the live operations dashboard",
        description:
          "The dashboard summarizes new requests, approvals, scheduled and completed work, upcoming installations, and package demand.",
        callout:
          "Counts recalculate from the same Applications sheet; review today’s dispatch panel before sending technicians.",
        screenTitle: "OPERATIONS DASHBOARD · DEMO",
        caption: "Dashboard layout and metrics are based on buildDashboard() in Code.js.",
        screen: `
          <div class="mock-appbar"><span class="mock-brand"><span class="mock-brand-mark">FW</span><span class="mock-appbar-title">FastWiFi ISP Dashboard</span></span><span class="mock-status blue">SAMPLE DATA</span></div>
          <div class="mock-kpis">
            <div class="mock-kpi"><span>Total applications</span><strong>3</strong></div>
            <div class="mock-kpi"><span>Awaiting approval</span><strong>0</strong></div>
            <div class="mock-kpi"><span>Scheduled installs</span><strong>1</strong></div>
            <div class="mock-kpi"><span>Completed installs</span><strong>1</strong></div>
          </div>
          <div class="mock-dashboard-lower">
            <div class="mock-chart-card"><div class="mock-card-title">Installation status · sample</div><div class="mock-chart-bars"><i style="height:78%"></i><i style="height:52%"></i><i style="height:28%"></i><i style="height:15%"></i></div><div class="mock-chart-legend"><span>Scheduled</span><span>Completed</span><span>Postponed</span></div></div>
            <div class="mock-upcoming-card"><div class="mock-card-title">Upcoming installations</div><div class="mock-upcoming-row"><strong>INS-2099-0002</strong><span>20 Jan 2099</span><span>Demo Tech</span></div><div class="mock-upcoming-row"><span>—</span><span>No other scheduled jobs</span><span>—</span></div></div>
          </div>
          <div class="mock-safe-note" style="margin:0 12px 12px">Illustrative counts only; no live sheet is connected.</div>`
      }
    ]
  },
  technician: {
    label: "TECHNICIAN JOURNEY",
    tab: "role-technician",
    steps: [
      {
        title: "See the assigned work",
        description:
          "The technician portal opens on the to-do list. Tabs separate To do, Completed, and All; search helps find a task by ID, town, or package.",
        callout:
          "The portal shows only the assigned task details needed for the visit.",
        screenTitle: "TECHNICIAN TASK LIST · DEMO",
        caption: "Tabs, search, and task cards mirror the technician portal in Portal.html.",
        screen: `
          <div class="mock-technician-app">
            <div class="mock-tech-header"><div><strong>FastWiFi · Technician tasks</strong><small>Demo Technician</small></div><span class="mock-tech-online"><span></span> Online</span></div>
            <div class="mock-tech-tabs"><span class="active">To do (1)</span><span>Completed (1)</span><span>All (2)</span><span style="margin-left:auto">⌕ Search</span></div>
            <div class="mock-task-card"><div class="mock-task-head"><div><div class="mock-task-id">INS-2099-0002</div><div class="mock-task-name">Sample Customer 02</div></div><span class="mock-status blue">SCHEDULED</span></div><div class="mock-task-meta"><span>📍 Demo Town · Sample Ward</span><span>📅 20 Jan 2099 · 09:00</span><span>📶 Demo 50 Mbps</span></div><button class="mock-task-action" type="button" disabled>Mark as completed</button></div>
            <div class="mock-safe-note" style="margin:10px 12px">Fictional customer and appointment details.</div>
          </div>`
      },
      {
        title: "Check the job details",
        description:
          "Open a task to review the Application ID, demo location, agreed installation time, and package before heading out.",
        callout:
          "If a detail is missing or the customer needs a new time, contact the admin before attempting the visit.",
        screenTitle: "TECHNICIAN TASK DETAIL · DEMO",
        caption: "Illustrates the portal's expandable task details and completion action.",
        screen: `
          <div class="mock-technician-app">
            <div class="mock-tech-header"><div><strong>‹ Task details</strong><small>Assigned installation</small></div><span class="mock-tech-online"><span></span> Updated</span></div>
            <div class="mock-task-card"><div class="mock-task-head"><div><div class="mock-task-id">INS-2099-0002</div><div class="mock-task-name">Sample Customer 02</div></div><span class="mock-status blue">SCHEDULED</span></div>
              <div class="mock-detail-row"><span>Customer</span><strong>Sample Customer 02</strong></div>
              <div class="mock-detail-row"><span>Phone</span><strong>0000000000 · demo</strong></div>
              <div class="mock-detail-row"><span>Area / landmark</span><strong>Demo Town · Demo Landmark</strong></div>
              <div class="mock-detail-row"><span>Package</span><strong>Demo 50 Mbps</strong></div>
              <div class="mock-detail-row"><span>Agreed slot</span><strong>20 Jan 2099 · 09:00</strong></div>
              <button class="mock-task-action" type="button" disabled>Mark as completed</button>
            </div>
          </div>`
      },
      {
        title: "Complete the visit—even offline",
        description:
          "Marking a task complete queues the update locally and syncs it to the application record. If the connection drops, the portal keeps the update waiting to sync.",
        callout:
          "The portal removes rejected or reassigned tasks from the retry queue so they do not get stuck.",
        screenTitle: "COMPLETION & SYNC · DEMO",
        caption: "Shows the portal's local completion queue and offline status behavior.",
        screen: `
          <div class="mock-technician-app">
            <div class="mock-tech-header"><div><strong>Task update saved</strong><small>Demo Technician · completion recorded</small></div><span class="mock-tech-online"><span></span> Local</span></div>
            <div class="mock-task-card"><div class="mock-task-head"><div><div class="mock-task-id">INS-2099-0002</div><div class="mock-task-name">Sample Customer 02</div></div><span class="mock-status green">COMPLETED</span></div><div class="mock-task-meta"><span>✓ Visit outcome saved</span><span>Time: 11:30</span></div></div>
            <div class="mock-sync-banner"><span aria-hidden="true">◷</span><span><strong>Waiting to sync (offline)</strong><br>The completion is saved on this device and will sync when connection returns.</span></div>
            <div class="mock-task-card"><div class="mock-task-head"><div><div class="mock-task-id">SYNC QUEUE</div><div class="mock-task-name">1 update waiting</div></div><span class="mock-status">PENDING</span></div><div class="mock-task-meta"><span>Local save ✓</span><span>Server update when online</span></div></div>
          </div>`
      }
    ]
  }
};

const roleTabs = Array.from(document.querySelectorAll(".role-tab"));
const tourPanel = document.getElementById("tour-panel");
const tourKicker = document.getElementById("tour-kicker");
const tourStepCount = document.getElementById("tourStepCount");
const tourStepTitle = document.getElementById("tourStepTitle");
const tourDescription = document.getElementById("tourDescription");
const tourCallout = document.querySelector("#tourCallout span:last-child");
const tourStepPicker = document.getElementById("tourStepPicker");
const tourProgressFill = document.getElementById("tourProgressFill");
const tourPrevious = document.getElementById("tourPrevious");
const tourNext = document.getElementById("tourNext");
const tourPlay = document.getElementById("tourPlay");
const tourPlayIcon = document.getElementById("tourPlayIcon");
const tourPlayLabel = document.getElementById("tourPlayLabel");
const mockScreen = document.getElementById("mockScreen");
const screenStageTitle = document.getElementById("screenStageTitle");
const screenCaption = document.getElementById("screenCaption");
const reducedMotionPreference = window.matchMedia("(prefers-reduced-motion: reduce)");

let activeRole = "customer";
let activeStep = 0;
let playTimer = null;

function stopWalkthrough() {
  if (playTimer !== null) {
    window.clearInterval(playTimer);
    playTimer = null;
  }
  tourPlay.setAttribute("aria-pressed", "false");
  tourPlayIcon.textContent = "▶";
  tourPlayLabel.textContent = reducedMotionPreference.matches
    ? "Manual steps only"
    : "Play walkthrough";
  tourPlay.disabled = reducedMotionPreference.matches;
}

function renderStepPicker(steps) {
  tourStepPicker.replaceChildren();
  steps.forEach((step, index) => {
    const button = document.createElement("button");
    button.className = "tour-step-dot";
    button.type = "button";
    button.setAttribute("aria-label", `Show step ${index + 1}: ${step.title}`);
    button.setAttribute("aria-controls", "mockScreen");
    if (index === activeStep) button.setAttribute("aria-current", "step");

    const number = document.createElement("span");
    number.textContent = String(index + 1).padStart(2, "0");
    const title = document.createElement("span");
    title.textContent = step.title;
    button.append(number, title);
    button.addEventListener("click", () => {
      stopWalkthrough();
      activeStep = index;
      renderTour();
    });
    tourStepPicker.appendChild(button);
  });
}

function renderTour() {
  const journey = journeys[activeRole];
  const step = journey.steps[activeStep];
  const stepNumber = String(activeStep + 1).padStart(2, "0");

  tourPanel.setAttribute("aria-labelledby", journey.tab);
  tourKicker.textContent = journey.label;
  tourStepCount.textContent = `${stepNumber} / ${String(journey.steps.length).padStart(2, "0")}`;
  tourStepTitle.textContent = step.title;
  tourDescription.textContent = step.description;
  tourCallout.textContent = step.callout;
  tourPrevious.disabled = activeStep === 0;
  tourNext.innerHTML = activeStep === journey.steps.length - 1
    ? "Replay role <span aria-hidden=\"true\">↺</span>"
    : "Next <span aria-hidden=\"true\">→</span>";
  tourProgressFill.style.width = `${((activeStep + 1) / journey.steps.length) * 100}%`;
  screenStageTitle.textContent = step.screenTitle;
  screenCaption.textContent = step.caption;
  mockScreen.innerHTML = step.screen;
  mockScreen.setAttribute("aria-label", step.screenTitle.replace(" · DEMO", ""));
  mockScreen.classList.remove("is-changing");
  if (!reducedMotionPreference.matches) {
    void mockScreen.offsetWidth;
    mockScreen.classList.add("is-changing");
  }
  renderStepPicker(journey.steps);
}

function selectRole(role, moveFocus) {
  if (!journeys[role]) return;
  stopWalkthrough();
  activeRole = role;
  activeStep = 0;
  roleTabs.forEach((tab) => {
    const selected = tab.dataset.role === role;
    tab.setAttribute("aria-selected", String(selected));
    tab.tabIndex = selected ? 0 : -1;
    if (selected && moveFocus) tab.focus();
  });
  renderTour();
}

roleTabs.forEach((tab, index) => {
  tab.addEventListener("click", () => selectRole(tab.dataset.role, false));
  tab.addEventListener("keydown", (event) => {
    let nextIndex = index;
    if (event.key === "ArrowRight") nextIndex = (index + 1) % roleTabs.length;
    else if (event.key === "ArrowLeft") nextIndex = (index - 1 + roleTabs.length) % roleTabs.length;
    else if (event.key === "Home") nextIndex = 0;
    else if (event.key === "End") nextIndex = roleTabs.length - 1;
    else return;

    event.preventDefault();
    selectRole(roleTabs[nextIndex].dataset.role, true);
  });
});

tourPrevious.addEventListener("click", () => {
  if (activeStep > 0) {
    stopWalkthrough();
    activeStep -= 1;
    renderTour();
  }
});

tourNext.addEventListener("click", () => {
  stopWalkthrough();
  const journey = journeys[activeRole];
  activeStep = activeStep === journey.steps.length - 1 ? 0 : activeStep + 1;
  renderTour();
});

tourPlay.addEventListener("click", () => {
  if (reducedMotionPreference.matches) return;
  if (playTimer !== null) {
    stopWalkthrough();
    return;
  }
  if (activeStep === journeys[activeRole].steps.length - 1) {
    activeStep = 0;
    renderTour();
  }
  tourPlay.setAttribute("aria-pressed", "true");
  tourPlayIcon.textContent = "Ⅱ";
  tourPlayLabel.textContent = "Pause walkthrough";
  playTimer = window.setInterval(() => {
    const lastStep = journeys[activeRole].steps.length - 1;
    if (activeStep >= lastStep) {
      stopWalkthrough();
      return;
    }
    activeStep += 1;
    renderTour();
  }, 4200);
});

reducedMotionPreference.addEventListener?.("change", () => {
  stopWalkthrough();
  renderTour();
});

stopWalkthrough();
renderTour();
