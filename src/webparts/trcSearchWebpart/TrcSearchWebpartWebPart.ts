import { Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneCheckbox
} from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import '@fortawesome/fontawesome-free/css/all.css';

export interface ITrcSearchWebpartWebPartProps {
  description: string;
   selectedLists: string[];
}
declare const $: any;

export default class TrcSearchWebpartWebPart extends BaseClientSideWebPart<ITrcSearchWebpartWebPartProps> {

  private availableLists: { key: string; text: string; isLibrary: boolean }[] = [];
  private allListsLoaded = false;

  public render(): void {
    this.domElement.innerHTML = `
      <div style="font-family:Segoe UI;padding:15px;">
        <input type="text" id="txtSearch" placeholder="Enter keyword..."
          style="width:70%;padding:8px;border:1px solid #ccc;border-radius:5px;">
        <button id="btnSearch"
          style="padding:8px 15px;background:#0078d4;color:white;border:none;border-radius:5px;">
          <i class="fa fa-search"></i> Search
        </button>
        <div id="searchResults" style="margin-top:20px;"></div>
      </div>
    `;

    this._loadExternalLibraries().then(() => this._bindEvents());
  }

  private _bindEvents(): void {
    const webUrl = this.context.pageContext.web.absoluteUrl;
    const $btn = $("#btnSearch");
    if ($btn.length === 0) return;

    $btn.off("click").on("click", () => {
      const selectedLists = this.properties.selectedLists || [];
      const query = ($("#txtSearch").val() || "").toString().trim();
      if (!query) {
        alert("Please enter a search keyword.");
        return;
      }

      $("#searchResults").html(`<p>🔍 Searching for '<b>${query}</b>'...</p>`);

      const pathFilters: string[] = [];
      if (selectedLists.indexOf("__all__") !== -1 || selectedLists.length === 0) {
        pathFilters.push(`Path:"${webUrl}/*"`);
      } else {
        selectedLists.forEach(sel => {
          const found = this.availableLists.filter(l => l.key === sel)[0];
          if (found) {
            const safe = encodeURIComponent(found.key);
            const path = found.isLibrary
              ? `${webUrl}/${safe}`
              : `${webUrl}/Lists/${safe}`;
            pathFilters.push(`Path:"${path}"`);
          }
        });
      }

      const filter = pathFilters.join(" OR ");
      const scopedQuery = `${filter} AND ${query}`;

      $.ajax({
        url: `${webUrl}/_api/search/query?querytext='${encodeURIComponent(
          scopedQuery
        )}'&trimduplicates=false&rowlimit=200&selectproperties='Title,Path,FileType,Author,LastModifiedTime'`,
        method: "GET",
        headers: { Accept: "application/json;odata=nometadata" },
        success: (data: any) => {
          const results = data?.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [];
          if (!results.length) {
            $("#searchResults").html("<p>No results found.</p>");
            return;
          }

          const itemsPerPage = 10;
          let currentPage = 1;
          const totalPages = Math.ceil(results.length / itemsPerPage);

          const renderTable = (page: number) => {
            const start = (page - 1) * itemsPerPage;
            const end = start + itemsPerPage;
            const pageResults = results.slice(start, end);

            let html = `
              <table class="table table-bordered table-hover" style="width:100%;border-collapse:collapse;">
                <thead class="table-light">
                  <tr>
                    <th style="width:50%;">Title</th>
                    <th style="width:20%;">Type</th>
                    <th style="width:30%;">Modified</th>
                  </tr>
                </thead>
                <tbody>
            `;

            pageResults.forEach((row: any) => {
              const cells = row.Cells.reduce((a: any, c: any) => {
                a[c.Key] = c.Value;
                return a;
              }, {});
              html += `
                <tr>
                  <td><a href="${cells.Path}" target="_blank" style="text-decoration:none;color:#0078d4;">
                    ${cells.Title || "(No Title)"}</a></td>
                  <td>${cells.FileType || "Item"}</td>
                  <td>${cells.LastModifiedTime ? new Date(cells.LastModifiedTime).toLocaleString() : ""}</td>
                </tr>`;
            });

            html += `</tbody></table>`;

            // ✅ Improved Pagination Controls
            html += `<nav aria-label="Search results pagination">
              <ul class="pagination justify-content-center">
                <li class="page-item ${page === 1 ? "disabled" : ""}">
                  <a class="page-link" href="#" id="prevPage">Previous</a>
                </li>`;

            // Always show first page
            html += `<li class="page-item ${page === 1 ? "active" : ""}">
              <a class="page-link page-number" href="#" data-page="1">1</a></li>`;

            // Left dots
            if (page > 3) {
              html += `<li class="page-item disabled"><span class="page-link">...</span></li>`;
            }

            // Show middle pages (2 before and 1 after current)
            const startPage = Math.max(2, page - 1);
            const endPage = Math.min(totalPages - 1, page + 1);
            for (let i = startPage; i <= endPage; i++) {
              html += `<li class="page-item ${i === page ? "active" : ""}">
                <a class="page-link page-number" href="#" data-page="${i}">${i}</a></li>`;
            }

            // Right dots
            if (page < totalPages - 2) {
              html += `<li class="page-item disabled"><span class="page-link">...</span></li>`;
            }

            // Always show last page
            if (totalPages > 1) {
              html += `<li class="page-item ${page === totalPages ? "active" : ""}">
                <a class="page-link page-number" href="#" data-page="${totalPages}">${totalPages}</a></li>`;
            }

            html += `<li class="page-item ${page === totalPages ? "disabled" : ""}">
                <a class="page-link" href="#" id="nextPage">Next</a>
              </li>
              </ul>
            </nav>`;

            $("#searchResults").html(html);

            // Pagination handlers
            $(".page-number").off("click").on("click", function (e: any) {
              e.preventDefault();
              currentPage = parseInt($(this).data("page"));
              renderTable(currentPage);
            });

            $("#prevPage").off("click").on("click", function (e: any) {
              e.preventDefault();
              if (currentPage > 1) {
                currentPage--;
                renderTable(currentPage);
              }
            });

            $("#nextPage").off("click").on("click", function (e: any) {
              e.preventDefault();
              if (currentPage < totalPages) {
                currentPage++;
                renderTable(currentPage);
              }
            });
          };

          renderTable(currentPage);

          const styleTag = document.createElement("style");
          styleTag.innerHTML = `
            table.table-hover tbody tr:hover {
              background-color: #eaf3ff !important;
              transition: background-color 0.2s ease-in-out;
            }
            .pagination .active .page-link {
              background-color: #0078d4;
              border-color: #0078d4;
            }
          `;
          document.head.appendChild(styleTag);
        },
        error: (err: any) => {
          console.error(err);
          $("#searchResults").html("<p style='color:red;'>Error fetching results.</p>");
        }
      });
    });
  }

  private _loadExternalLibraries(): Promise<void> {
    return new Promise<void>(resolve => {
      if (!document.querySelector('link[href*="bootstrap"]')) {
        const css = document.createElement("link");
        css.rel = "stylesheet";
        css.href = "https://trccompanies.sharepoint.com/:u:/r/jquery/bootstrap.min.css";
        document.head.appendChild(css);
      }
      /*if (!document.querySelector('link[href*="font-awesome"]')) {
        const fa = document.createElement("link");
        fa.rel = "stylesheet";
        fa.href = "https://trccompanies.sharepoint.com/:u:/r/sites/Testing/AnilTesting52-Anil/SiteAssets/all.min.css";
        document.head.appendChild(fa);
      }*/
      if (typeof $ === "undefined") {
        const jq = document.createElement("script");
        jq.src = "https://trccompanies.sharepoint.com/:u:/r/jquery/jquery-3.6.0.min.js";
        jq.onload = () => resolve();
        document.head.appendChild(jq);
      } else resolve();
    });
  }

  private loadLists(): Promise<any[]> {
    if (this.allListsLoaded) return Promise.resolve(this.availableLists);
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Title,BaseTemplate,Hidden,RootFolder/Name&$expand=RootFolder&$filter=Hidden eq false`;
    return this.context.spHttpClient
      .get(url, SPHttpClient.configurations.v1)
      .then((res: SPHttpClientResponse) => res.json())
      .then((data: any) => {
        const items = data.value || [];
        this.availableLists = items
          .filter((l: any) => l.BaseTemplate === 100 || l.BaseTemplate === 101)
          .map((l: any) => ({
            key: l.RootFolder.Name,
            text: l.Title,
            isLibrary: l.BaseTemplate === 101
          }));
        this.allListsLoaded = true;
        return this.availableLists;
      });
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const fields: any[] = [];

    if (!this.availableLists.length) {
      this.loadLists().then(() => this.context.propertyPane.refresh());
      return { pages: [{ header: { description: "Loading lists..." }, groups: [] }] };
    }

    const selectedLists = this.properties.selectedLists || [];

    fields.push(
      PropertyPaneCheckbox("__all__", {
        text: "Select All Lists and Libraries",
        checked: selectedLists.indexOf("__all__") != -1
      })
    );

    this.availableLists.forEach(l => {
      fields.push(
        PropertyPaneCheckbox(l.key, {
          text: `${l.text} (${l.isLibrary ? "Library" : "List"})`,
          checked: selectedLists.indexOf(l.key) != -1
        })
      );
    });

    return {
      pages: [
        {
          header: { description: "Select Lists/Libraries to Search" },
          groups: [{ groupName: "Available Lists", groupFields: fields }]
        }
      ]
    };
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    let selected = [...(this.properties.selectedLists || [])];

    if (propertyPath === "__all__") {
      selected = newValue ? ["__all__"] : [];
    } else {
      if (newValue) {
        if (selected.indexOf(propertyPath) === -1) {
          selected.push(propertyPath);
        }
      } else {
        selected = selected.filter(k => k !== propertyPath);
      }
    }

    this.properties.selectedLists = selected;
    this.context.propertyPane.refresh();
    console.log("Saved lists:", this.properties.selectedLists);
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }
}
