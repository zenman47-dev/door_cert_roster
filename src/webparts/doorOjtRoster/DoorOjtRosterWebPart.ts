import { Version } from '@microsoft/sp-core-library';

import {
  type IPropertyPaneConfiguration,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPComponentLoader } from '@microsoft/sp-loader';
import styles from './DoorOjtRosterWebPart.module.scss';
import * as strings from 'DoorOjtRosterWebPartStrings';
import $ from 'jquery';

export interface IDoorOjtRosterWebPartProps {
  description: string;
  test2: string;
}

export default class DoorOjtRosterWebPart extends BaseClientSideWebPart<IDoorOjtRosterWebPartProps> {

  

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  


  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: string, newValue: string): void {
  super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);

  if (propertyPath === 'test2' && oldValue !== newValue) {
    this.properties.test2 = newValue;

    // Trigger re-render of the web part
    this.render();
  }
}




  public render(): void {
 const countsBySkillTitle: { [skillTitle: string]: number } = {}; // ✅ GLOBAL SCOPE for this render
 const normalize = (s: string | number | null | undefined): string =>
  String(s ?? '').replace(/^0+/, '').trim().toLowerCase();
const showTableLoading = (): void => { $("#table-loading").removeClass("d-none"); };
const hideTableLoading = (): void => { $("#table-loading").addClass("d-none"); };
const showEmployeeModalFallback = (): void => {
  const modalEl = document.getElementById("employeeModal");
  if (!modalEl) {
    return;
  }

  modalEl.classList.add("show");
  modalEl.setAttribute("style", "display:block;");
  modalEl.removeAttribute("aria-hidden");
  document.body.classList.add("modal-open");

  if (!document.getElementById("employeeModalBackdrop")) {
    const backdrop = document.createElement("div");
    backdrop.id = "employeeModalBackdrop";
    backdrop.className = "modal-backdrop fade show";
    document.body.appendChild(backdrop);
  }
};
const hideEmployeeModalFallback = (): void => {
  const modalEl = document.getElementById("employeeModal");
  if (modalEl) {
    modalEl.classList.remove("show");
    modalEl.setAttribute("style", "display:none;");
    modalEl.setAttribute("aria-hidden", "true");
  }

  const backdrop = document.getElementById("employeeModalBackdrop");
  if (backdrop) {
    backdrop.remove();
  }
  document.body.classList.remove("modal-open");
};
const openEmployeeModal = (): void => {
  const modalEl = document.getElementById("employeeModal");
  if (!modalEl) {
    return;
  }

  const bootstrapApi = (window as unknown as {
    bootstrap?: {
      Modal: {
        getOrCreateInstance?: (el: Element) => { show: () => void };
        new (el: Element): { show: () => void };
      };
    };
  }).bootstrap;

  if (bootstrapApi?.Modal) {
    const modalInstance = typeof bootstrapApi.Modal.getOrCreateInstance === "function"
      ? bootstrapApi.Modal.getOrCreateInstance(modalEl)
      : new bootstrapApi.Modal(modalEl);
    modalInstance.show();
    return;
  }

  SPComponentLoader.loadScript("https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js")
    .then(() => {
      const loadedBootstrapApi = (window as unknown as {
        bootstrap?: {
          Modal: {
            getOrCreateInstance?: (el: Element) => { show: () => void };
            new (el: Element): { show: () => void };
          };
        };
      }).bootstrap;

      if (!loadedBootstrapApi?.Modal) {
        showEmployeeModalFallback();
        return;
      }

      const modalInstance = typeof loadedBootstrapApi.Modal.getOrCreateInstance === "function"
        ? loadedBootstrapApi.Modal.getOrCreateInstance(modalEl)
        : new loadedBootstrapApi.Modal(modalEl);
      modalInstance.show();
    })
    .catch(error => {
      console.error("Failed to load Bootstrap JS for modal:", error);
      showEmployeeModalFallback();
    });
};
const bindEmployeeModalHandler = (): void => {
  $(document)
    .off("click.employeeModalClose", "#employeeModal [data-bs-dismiss='modal']")
    .on("click.employeeModalClose", "#employeeModal [data-bs-dismiss='modal']", function (e: JQuery.ClickEvent): void {
      const bootstrapApi = (window as unknown as {
        bootstrap?: {
          Modal: {
            getOrCreateInstance?: (el: Element) => { hide: () => void };
            new (el: Element): { hide: () => void };
          };
        };
      }).bootstrap;

      const modalEl = document.getElementById("employeeModal");
      if (!modalEl) {
        return;
      }

      if (bootstrapApi?.Modal) {
        const modalInstance = typeof bootstrapApi.Modal.getOrCreateInstance === "function"
          ? bootstrapApi.Modal.getOrCreateInstance(modalEl)
          : new bootstrapApi.Modal(modalEl);
        modalInstance.hide();
        return;
      }

      e.preventDefault();
      hideEmployeeModalFallback();
    });

  $(document)
    .off("click.employeeModalBackdrop", "#employeeModal")
    .on("click.employeeModalBackdrop", "#employeeModal", function (e: JQuery.ClickEvent): void {
      if (e.target === this) {
        hideEmployeeModalFallback();
      }
    });

  $(document)
    .off("click.employeeModal", ".employee-link")
    .on("click.employeeModal", ".employee-link", function (e: JQuery.ClickEvent): void {
      e.preventDefault();
      openEmployeeModal();

      const empId = $(this).data("empid");
      if (!empId) {
        $("#employeeModalBody").html("<p>Unable to load employee details.</p>");
        return;
      }

      $("#employeeModalBody").html("<p>Loading employee details...</p>");

      $.get(
        `https://parrco.sharepoint.com/_api/web/lists/getbytitle('EmployeeList')/items?$filter=Employee_x0020_Number eq '${empId}'`,
        (data: { value?: Array<Record<string, unknown>> }) => {
          const emp = data?.value?.[0] as {
            location?: string;
            Name?: string;
            title0?: string;
            Skills?: string;
          } | undefined;
          if (!emp) {
            $("#employeeModalBody").html("<p>Employee record not found.</p>");
            return;
          }

          const locationDisplay = typeof emp.location === "string" ? emp.location.slice(0, -4) : "";
          $("#employeeModal .modal-title").html(
            `<strong><span class="fs-5">${emp.Name || ""}</span></strong> (${empId})<br>
            <span style="margin-top:-5px;">${locationDisplay}</span><br>
            <span style="margin-top:-5px;">${emp.title0 || ""}</span>`
          );

          let AsSkills: IAssignedSkill[] = [];
          try {
            const parsed = emp.Skills ? JSON.parse(emp.Skills) : [];
            if (Array.isArray(parsed)) {
              AsSkills = parsed as IAssignedSkill[];
            } else if (parsed && typeof parsed === "object") {
              AsSkills = [parsed as IAssignedSkill];
            }
          } catch (err) {
            console.error("Error parsing Skills JSON for", empId, err);
            AsSkills = [];
          }

          $.get(
            "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_SkillList')/items?$orderby=Title asc&$top=5000",
            (data4: { value?: Array<{ Title?: string; Description?: string }> }) => {
              const SkillsData = data4?.value || [];
              const empSkillByCode = new Map(
                (AsSkills || []).map(s => [(s.Code || "").trim().toLowerCase(), s])
              );

              let tableRows = "";
              for (const s of SkillsData) {
                const codeNorm = (s.Title || "").trim().toLowerCase();
                const empSkill = empSkillByCode.get(codeNorm);
                if (!empSkill) continue;

                const skillTitle = empSkill.Code || s.Title || "-";
                const skillDesc = s.Description || skillTitle;
                const effDate = empSkill.AssessedOn
                  ? new Date(new Date(empSkill.AssessedOn).getTime() + new Date().getTimezoneOffset() * 60000)
                    .toLocaleDateString()
                  : "-";
                const profLevel = empSkill.Proficiency || "-";
                const assessedBy = empSkill.AssessedBy || "-";

                tableRows += `
                  <tr>
                    <td>
                      <strong>${skillDesc}</strong><br>
                      <small>${skillTitle}</small>
                    </td>
                    <td>${effDate}</td>
                    <td style="text-align:center;">${profLevel}</td>
                    <td>${assessedBy}</td>
                  </tr>
                `;
              }

              if (!tableRows) {
                $("#employeeModalBody").html("<p>No skills found for this employee.</p>");
                return;
              }

              $("#employeeModalBody").html(`
                <table class="table table-bordered table-sm mt-3">
                  <thead class="table-light">
                    <tr>
                      <th>Certification</th>
                      <th>Date Acquired</th>
                      <th style="text-align:center;">Proficiency Level</th>
                      <th>Assessed By</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${tableRows}
                  </tbody>
                </table>
              `);
            },
            "json"
          ).fail(() => {
            $("#employeeModalBody").html("<p>Unable to load certification catalog.</p>");
          });
        },
        "json"
      ).fail(() => {
        $("#employeeModalBody").html("<p>Unable to load employee details.</p>");
      });
    });
};


 // Define interface for Assigned Skills JSON
  interface IAssignedSkill {
  Code?: string;        // Skill code/title
  Proficiency?: string; // "In Training", "2", "3", etc.
  AssessedOn?: string;  // Date string
  AssessedBy?: string;  // Person who assessed
}

   interface ISharePointListResponse<T> {
    value: T[];
   }

   interface IEmployeeListItem {
    Hire_x0020_date: string;
    Employee_x0020_Number: string;
    Name: string;
    title0: string;
    Skills?: string;
    [key: string]: unknown;
   }

   interface ISkillListItem {
    Title: string;
    field_1?: string;
    [key: string]: unknown;
   }

   interface IBudgetActualItem {
    field_1?: string;
    field_3?: string;
    field_4?: string | number;
    field_5?: string | number;
    [key: string]: unknown;
   }

   interface IDocLinkItem {
    Title?: string;
    field_2?: string;
    [key: string]: unknown;
   }

   interface ILocationListItem {
    Title?: string;
    field_1?: string;
    Description?: string;
    [key: string]: unknown;
   }

  SPComponentLoader.loadCss('https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css');
  SPComponentLoader.loadCss('https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.css');
  SPComponentLoader.loadCss('https://cdn.jsdelivr.net/npm/bootstrap-table@1.24.1/dist/bootstrap-table.min.css');
  SPComponentLoader.loadScript('https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js')
  .catch(error => console.error("Failed to load Bootstrap JS:", error));
  SPComponentLoader.loadScript('https://cdn.jsdelivr.net/npm/bootstrap-table@1.24.1/dist/bootstrap-table.min.js')
  .catch(error => console.error("Failed to load Bootstraptable JS:", error));

//const valueToSend = this.properties.test2;
const valueToSend = this.properties.test2 || $('#locationDropdown').val();
const sanitizedValue = String(valueToSend ?? '').replace(/^0+/, '');

  
// For Title
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_LocationList')/items?$filter=Title eq '" + valueToSend + "'", function( data: { value: Array<{ Description?: string }> } ) {
  const nameValue = data.value[0]?.Description || "";
  $("#Title").text(nameValue);
  console.log("LocationDisplay:", data);
},"json");


// For Dropdown - Location
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_LocationList')/items?$OrderBy=Title asc", function( data: { value: Array<Record<string, unknown>> } ) {
   console.log("LocationDropdown:", data ); 
},"json");

// For Skills Bridge
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_SkillList')/items?$filter=startswith(Title,'063')&$OrderBy=Title asc", function( data: { value: Array<Record<string, unknown>> } ) {
   console.log("Skills-Bridge:", data.value ); 
},"json");

// For Location Bridge
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_LocationList')/items", function( data: { value: Array<Record<string, unknown>> } ) {
   console.log("Location-Bridge:", data.value ); 
},"json");

// For DocURL Bridge
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('SkillDocURL')/items", function( data: { value: Array<Record<string, unknown>> } ) {
   console.log("DocURL-Bridge:", data.value ); 
},"json");

// For BudgetedActual Bridge

$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_BudgetedActual')/items?$filter=field_1 eq '" + sanitizedValue + "'", function( data: { value: Array<Record<string, unknown>> } ) {
   console.log("BudgetedActual-Bridge:", data.value ); 
},"json");

showTableLoading();
// Get Employees, Skills and Assigned Skills
$.get( "https://parrco.sharepoint.com/_api/web/lists/getbytitle('EmployeeList')/items?$top=5000&$filter=substringof('door', Department) and substringof('" + valueToSend + "', Department)&$orderby=Last_x0020_name asc", function( data: ISharePointListResponse<IEmployeeListItem> ) { 
  const EmployeeData = data.value;
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_SkillList')/items?$filter=startswith(Title,'063')&$OrderBy=Title asc", function( data4: ISharePointListResponse<ISkillListItem> ) {
const SkillsData = data4.value;  





 let bodyrow = "";
 console.log( "Skills Data:", SkillsData ) 
 console.log( "Employee Data:", EmployeeData )

 $.each(EmployeeData, function(index: number, emp: IEmployeeListItem) {   //Emp Loop Start

  bodyrow += "<tr>";
    const dateObj = new Date(emp.Hire_x0020_date);
     const formattedDate = `${("0" + (dateObj.getMonth() + 1)).slice(-2)}/` +
                      `${("0" + dateObj.getDate()).slice(-2)}/` +
                                  `${dateObj.getFullYear().toString().slice(-2)}`;

  bodyrow += `<td nowrap>
  <a href="#" 
     class="employee-link link-underline link-underline-opacity-50 text-reset" 
     data-empid="${emp.Employee_x0020_Number}" 
     data-empname="${emp.Name}" 
     data-title="${emp.title0}" 
     data-bs-toggle="modal" 
     data-bs-target="#employeeModal">
    ${emp.Name}
  </a>
</td>`;
  bodyrow += "<td nowrap>" + emp.title0 + "</td>";
  bodyrow += "<td nowrap style='text-align:center;'>" + formattedDate +"</td>";
  
  $.each(SkillsData, function(index: number, aSkill: ISkillListItem) { // Skills Loop start

//  console.log("EmployeeData for", emp.Employee_x0020_Number, emp.Skills);


  // Find if employee has this skill by Code
let skills = [];

if (emp.Skills) {
  try {
    let parsed =  JSON.parse(emp.Skills);
    if (!Array.isArray(parsed)) {
    parsed = [parsed];
    }
    skills = Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    console.warn("Failed to parse Skills JSON:", emp.Skills, e);
    skills = [];
  }
}
 // Find matching skill by Code
 
const assigned = (skills.filter(skill => normalize(skill.Code) === normalize(aSkill.Title)))[0];


  if (assigned) {
  const key = normalize(aSkill.Title);
  countsBySkillTitle[key] = (countsBySkillTitle[key] || 0) + 1;
 
  const CertDate = new Date(assigned.AssessedOn);
  const correctedDate = new Date(CertDate.getTime() + CertDate.getTimezoneOffset() * 60000);
  const formattedDate = `${("0" + (correctedDate.getMonth() + 1)).slice(-2)}/` +
                        `${("0" + correctedDate.getDate()).slice(-2)}/` +
                        `${correctedDate.getFullYear().toString().slice(-2)}`;

  const oneYearAgo = new Date();
  oneYearAgo.setFullYear(oneYearAgo.getFullYear() - 1);

  const threeYearAgo = new Date();
  threeYearAgo.setMonth(threeYearAgo.getMonth() - 33);
  
  const prof = assigned.Proficiency.toString().trim();
   // console.log("Proficiency for", emp.Employee_x0020_Number, "Skill:", aSkill.Title, "Code", assigned.Code, "is", prof, "Assigned:", assigned);
  let cssClass = "";
  let cellText = formattedDate;

  if (prof === "In Training") {
    cssClass = "table-info";
    cellText = "In Training";
  } else if (prof === "Suspended") {
    cssClass = "table-secondary";
    cellText = "Suspended";
  } else if (CertDate < oneYearAgo) {
    cssClass = "table-warning";
  }  else if (prof === "2") {
    // cssClass = "table-success";
    cssClass = "table-light";
  } else if (prof === "3") {
    // cssClass = "table-danger";
    cssClass = "table-light";
  }

  // 🔑 Add placeholder <td> with dataset for later link injection
  bodyrow += `<td class="${cssClass}" 
                  style="text-align:center; white-space:nowrap;" 
                  data-empid="${emp.Employee_x0020_Number}" 
                  data-skillcode="${assigned.Code}">
                ${cellText}
              </td>`;
} else {
  bodyrow += "<td></td>";
}


}); // Skills Loop End

 }); //Emp Loop End
bodyrow += "</tr>";

// console.log("Raw data:", data);


//
$.get( "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_BudgetedActual')/items?$filter=field_1 eq '" + sanitizedValue + "'", function( data20: ISharePointListResponse<IBudgetActualItem> ) {
const BgtAct = data20.value;  
console.log( "BudgetedActual Data:", BgtAct ) 

 // Normalize SkillsData by stripping leading zeros from Title
  interface ISkillData {
    Title: string;
    field_1?: string;
    [key: string]: unknown;
  }

  interface ICleanedSkillData extends ISkillData {
    CleanTitle: string;
  }

  const CleanedSkillsData: ICleanedSkillData[] = SkillsData.map((skill: ISkillData): ICleanedSkillData => ({
    ...skill,
   CleanTitle: normalize(skill.Title)
  }));



 const ColumnSpan = 3 + CleanedSkillsData.length
// const ColumnSpan2 = 2 + CleanedSkillsData.length
bodyrow  += "<tr class='table-primary'>";
bodyrow  += "<th colspan="+ColumnSpan+"> Allocations </th>";
bodyrow  += "<tr>";

let rowSum = 0;

bodyrow += "<tr>";
bodyrow += "<td> Proficiency Lvl 1 </td>";
bodyrow += "<td colspan=2> <strong>Budgeted Actual</strong> </td>";

$.each(CleanedSkillsData, function(index: number, skills2: ICleanedSkillData) {
 const matchingBudgets = BgtAct.filter((budget: IBudgetActualItem) =>
  normalize(String(budget.field_3 ?? '')) === skills2.CleanTitle
);

  console.log("Skill:", skills2.CleanTitle, "Matches:", matchingBudgets.length);

  if (matchingBudgets.length > 0) {
    $.each(matchingBudgets, function(_: number, Budget: { field_4?: string | number }) {
      const rawVal = String(Budget.field_4 || '').trim();
      const val = parseFloat(rawVal) || 0;
      rowSum += val;
      bodyrow += "<td style='text-align: center;'>" + val + "</td>";
    });
  } else {
    bodyrow += "<td style='text-align: center;'>0</td>";
  }
});

console.log("Final rowSum:", rowSum);




bodyrow  += "</tr>";
bodyrow  += "<tr>";
bodyrow  += "<td class='table-success'> Proficiency Lvl 2 </td>";
bodyrow  += "<td colspan=2> <strong>Actual + Support Training Goal</strong> </td>";
$.each(CleanedSkillsData, function(index: number, skills3: ICleanedSkillData) {
const matchingGoals = BgtAct.filter((goal: IBudgetActualItem) =>
  String(goal.field_3 ?? '').replace(/^0+/, '').trim().toLowerCase() ===
  String(skills3.CleanTitle ?? '').trim().toLowerCase()
);

  if (matchingGoals.length > 0) {
    $.each(matchingGoals, function(_: number, Goal: { field_5?: string | number }) {
      bodyrow += "<td style='text-align: center;'>" + Goal.field_5 + "</td>";
    });
  } else {
    bodyrow += "<td style='text-align: center;'>0</td>"; // fallback if no match
  }
});


bodyrow  += "</tr>";

bodyrow  += "<tr>";
bodyrow  += "<td class='table-danger'> Proficiency Lvl 3 </td>";
bodyrow  += "<td colspan='10'></td>";
bodyrow  += "<td colspan='5' style='text-align:right;padding-right:10px;'>Budgeted Actual Total: " + rowSum + " </td>";
bodyrow  += "</tr>";

// bodyrow  += "<tr>";
// bodyrow  += "<td colspan="+ColumnSpan+">" + "<hr style='margin-top:2px;margin-bottom:2px;'>" + "</td>";
// bodyrow  += "</tr>";

bodyrow  += "<tr>";
bodyrow  += "<td class='table-warning'> Certification Expired </td>";
bodyrow  += "<td colspan=2> <strong>Total</strong> </td>";
$.each(CleanedSkillsData, function(index: number, aSkill: ICleanedSkillData) {
    const key = aSkill.CleanTitle?.trim().toLowerCase();
    const count = countsBySkillTitle[key] || 0;
    bodyrow += `<td style='text-align:center'>${count}</td>`;
});
bodyrow  += "</tr>";

bodyrow  += "<tr>";
bodyrow  += "<td></td>";
bodyrow  += "<td colspan=2> <strong>Variance</strong> </td>";
$.each(CleanedSkillsData, function(index: number, aSkill: ICleanedSkillData) {
  const matchingGoals = BgtAct.filter(// ...existing code...
(goal: IBudgetActualItem) =>
  String(goal.field_3 ?? '').replace(/^0+/, '').trim().toLowerCase() === aSkill.CleanTitle
// ...existing code...
  );

  if (matchingGoals.length > 0) {
    $.each(matchingGoals, function(_: number, Goal: { field_5?: string | number }) {
      const key = aSkill.CleanTitle;
      const count = countsBySkillTitle[key] || 0;
      const goalValue = Number(Goal.field_5 ?? 0);
      const Varance = Math.abs(count - goalValue);

      bodyrow += "<td style='text-align:center'>" + (Varance > 0 ? "+" + Varance : Varance) + "</td>";
    });
  } else {
    const key = aSkill.CleanTitle;
   const count = countsBySkillTitle[key] || 0;
    bodyrow += "<td style='text-align:center'>" + count + "</td>"; // fallback if no Goal match
  }
});
bodyrow  += "</tr>";



// Attach PDF Links to cells with data-empid and data-skillcode if file exists
function attachPdfLinks(): void {
  const siteUrl = "https://parrco.sharepoint.com";
  const folderPath = "/Cert_Roster_Documents/certifications";
  const siteUrl2 = "https://parrco.sharepoint.com";

  $("#data-table td[data-empid][data-skillcode]").each(function () {
    const $td = $(this);
    const empId = $td.data("empid");
    const skillCode = $td.data("skillcode");
    const fileName = `${empId}_${skillCode}.pdf`;

    const checkUrl = `${siteUrl}${folderPath}/${fileName}`;
                                         
    $.ajax({
      url: checkUrl,
      method: "GET",
      headers: { "Accept": "application/json;odata=nometadata" },
      success: function () {
        const fileUrl = `${siteUrl2}${folderPath}/${fileName}`;
        const cellText = $td.text();
        $td.html(`<a href="${fileUrl}" target="_blank" class="link-underline link-underline-opacity-50 text-reset" >${cellText}</a>`);
      },
      error: function () {
        // file not found → do nothing
      }
    });
  });
}

  $("#data-table tbody").html(bodyrow);
  attachPdfLinks();
 // ✅ hide when table is ready
  hideTableLoading();
 
},"json").fail(hideTableLoading);   

},"json").fail(hideTableLoading);
},"json").fail(hideTableLoading);





 

// Get Skills For Table Header
$.get(
  "https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_SkillList')/items?$filter=startswith(Title,'063')&$orderby=Title asc",
  function (data: { value?: ISkillListItem[] }) {
    const SkillsData = (data && data.value) ? data.value : [];

    $.get(
      "https://parrco.sharepoint.com/_api/web/lists/getbytitle('CertRoster_SkillDocURL')/items?$orderby=Title asc",
      function (data30: { value?: IDocLinkItem[] }) {
        const DocLinks = (data30 && data30.value) ? data30.value : [];
        console.log("DocLinks for Header:", DocLinks);

        let headercol = "";
        headercol += "<tr>";
        headercol += "<th>Employee Name</th>";
        headercol += "<th>Job Title</th>";
        headercol += "<th>Seniority Date</th>";

        $.each(SkillsData, function (index: number, skill: ISkillListItem) {
          const skillTitle = (skill?.Title || "").trim();
          if (skillTitle.indexOf("063") === 0) {
            // Find matching doc link without using Array.prototype.find
            let matchingLink: Record<string, unknown> | null = null;
            const targetTitle = skillTitle.toLowerCase();

            for (let i = 0; i < DocLinks.length; i++) {
              const linkTitle = (DocLinks[i]?.Title || "").trim().toLowerCase();
              if (linkTitle === targetTitle) {
                matchingLink = DocLinks[i];
                break;
              }
            }

            // Use field_2 (renamed from Link)
            const safeUrl = matchingLink?.field_2; // don't re-encode

            if (safeUrl) {
              headercol += `<th style="text-align:center;">
                <a href="${safeUrl}" target="_blank" rel="noopener" style="text-decoration:none;">${skill.Description || ""}</a>
              </th>`;
            } else {
              headercol += `<th style="text-align:center;">${skill.Description || ""}</th>`;
            }
          }
        });

        headercol += "</tr>";
        $("#data-table thead").html(headercol);
      },
      "json"
    );
  },
  "json"
);





    this.domElement.innerHTML = `
    <div class="container">
    <div id="ojtWebPartContent">
   
    <div class="row fullWidth">
   <div class="col-md-5 d-flex align-items-center gap-2">
  <h5 class="mb-0 text-nowrap">Door OJT Roster for</h5>
  <select 
    class="form-select form-select-sm" 
    style="width: 225px; font-size: 1.25rem; font-weight: 500; line-height: 1.5;margin-left: -8px; " 
    aria-label="Select location" 
    id="locationDropdown">
    <option></option>
  </select>
</div>
    <div class="col d-flex justify-content-end align-items-center gap-2" >
   
  
   <button type="button" class="btn btn-sm btn-primary" data-bs-toggle="tooltip" title="Print This Document" id="printWebPart">
    Print Roster <i class="bi bi-printer" style="font-size: 1rem"></i>
        </button>

<script>
  const tooltipTriggerList = [].slice.call(document.querySelectorAll('[data-bs-toggle="tooltip"]'));
  tooltipTriggerList.map(function (tooltipTriggerEl) {
    return new bootstrap.Tooltip(tooltipTriggerEl);
  });
</script>



    </div>
  </div>
    
    <div class="table-responsive" style="max-width:100%; overflow-x:auto;">
     <table class="table table-sm table-bordered border-primary table-striped-columns table-hover w-auto" id="data-table">
      <thead></thead>
      <tbody>
      </tbody>
      
    </table>
   
     <div id="table-loading"
       class="position-absolute top-0 start-0 w-100 h-100 d-none d-flex align-items-center justify-content-center"
       style="z-index:10; background: rgba(255,255,255,.85);">
    <div class="text-center">
      <div class="spinner-border" role="status" aria-label="Loading roster"></div>
      <div class="mt-2 fw-semibold">Loading roster…</div>
    </div>
  </div>
</div>
 <!--- Modal Start ---->
      <div class="modal fade" id="employeeModal" tabindex="-1" aria-labelledby="employeeModalLabel" aria-hidden="true">
  <div class="modal-dialog modal-dialog-scrollable">
    <div class="modal-content">
      <div class="modal-header">
        <div class="modal-title"></div>
        <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="Close"></button>
      </div>
      <div class="modal-body" id="employeeModalBody">
        <p>Loading...</p>
      </div>
    </div>
  </div>
</div>
 <!--- Modal End --->     


    </div>
 </div>
 </div>

    <!---
    <section class="${styles.doorOjtRoster} ${!!this.context.sdks.microsoftTeams ? styles.teams : ''}">
      <div class="${styles.welcome}">
        <img alt="" src="${this._isDarkTheme ? require('./assets/welcome-dark.png') : require('./assets/welcome-light.png')}" class="${styles.welcomeImage}" />
        <h2>Well done, ${escape(this.context.pageContext.user.displayName)}!</h2>
        <div>${this._environmentMessage}</div>
        <div>Web part property value: <strong>${escape(this.properties.description)}</strong></div>
      </div>
    </section> --->
    `;

   bindEmployeeModalHandler();

 $.get("https://parrco.sharepoint.com/sites/TrainingDev/_api/web/lists/getbytitle('door_LocationList')/items?$OrderBy=ID asc", (data: ISharePointListResponse<ILocationListItem>) => {
  const defaultLocation = this.properties.test2 || '02';
  let options = "";
  $.each(data.value, function(index: number, item: { Title?: string; Description?: string }) {
    const selectedAttr = (item.Title === defaultLocation) ? 'selected' : '';
    options += `<option value="${item.Title}" ${selectedAttr}>${item.Description || item.Title}</option>`;
  });
  $('#locationDropdown').html(options);
  console.log("Location list data:", data);
},"json");

    
    $('#locationDropdown').on('change', () => {
  const selectedValue = $('#locationDropdown').val() as string || '02';

  // Store new value in the class (or properties)
  this.properties.test2 = selectedValue;

  // ✅ Rerender the web part
  this.render();
});

$('#printWebPart').on('click', () => {
  const content = document.getElementById('ojtWebPartContent');
  const printWindow = window.open('', '', 'height=1000,width=1440');
  
  if (printWindow && content) {
    printWindow.document.write(`
   <html>
  <head>
    <title>Lumber OJT Roster</title>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css">
    <style>
      @page {
        size: A4 landscape;
        margin: 0.5in;
      }

      html, body {
        margin: 0;
        padding: 0;
        font-size: 10pt;
        width: 100%;
        height: 100%;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }

      body {
        transform: scale(0.9); /* Shrink entire content slightly */
        transform-origin: top left;
        overflow: hidden;
      }

      #ojtWebPartContent {
        width: 110%;
        overflow-x: visible !important;
      }

      table {
        width: 150%;
        table-layout: fixed;
        border-collapse: collapse;
        font-size: 8.5pt;
      }

      th, td {
       
        padding: 4px;
        text-align: center;
        border: 1px solid #ccc;
        overflow: hidden;
        text-overflow: ellipsis;
      }

      tr {
        page-break-inside: avoid;
      }
    </style>
  </head>
  <body>
    <div id="ojtWebPartContent">
      ${content.innerHTML}
    </div>
  </body>
</html>

    `);

    printWindow.document.close();
    printWindow.focus();

    setTimeout(() => {
      printWindow.print();
      printWindow.close();
    }, 500);
  }
});


  }

  

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
       if (!this.properties.test2) {
    this.properties.test2 = '02'; // set default if not defined
  }
    });
   
  
  }

  

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: 'OJT Roster'
          },
          groups: [
            {
              groupFields: [
                PropertyPaneDropdown('test2' , {
              label: 'Select a Location',
              selectedKey: this.properties.test2 || '02',
              options: [
                { key: '02', text: 'NW 19th' },
                { key: '03', text: 'Raleigh Hills' },
                { key: '05', text: 'MLK' },
                { key: '06', text: 'Rockwood' },
                { key: '08', text: 'West Linn' },
                { key: '09', text: 'Vancouver' },
                { key: '10', text: 'Logistics' },
                { key: '11', text: 'Bend' },
                { key: '12', text: 'Hillsboro' },
                { key: '14', text: 'Newberg' },
                { key: '15', text: 'Salem' },
                { key: '18', text: 'Prineville' },
                { key: '20', text: 'Burns' },
                { key: '21', text: 'Medford' },
                { key: '22', text: 'Forest Grove' },
                { key: '23', text: 'Albany' },
                { key: '24', text: 'Pasco' },
                { key: '25', text: 'Springfield' },
                { key: '26', text: 'Ridgefield' },
                { key: '28', text: 'Marysville' },
                { key: '29', text: 'Tacoma' },
                { key: '32', text: 'Bothell' },
                { key: '33', text: 'Win Doors' },
                { key: '35', text: 'Spokane' },
                { key: '36', text: 'Damascus' },
                { key: '37', text: 'Woodinville' },
                { key: '38', text: 'Rochrster' }
              ],
              
              })
              ]
            }
          ]
        }
      ]
    };
  }
}
