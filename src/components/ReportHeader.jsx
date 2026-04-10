/**
 * ReportHeader - The letterhead/header that appears on every printed report.
 * Matches the sample report exactly: logo, company name, address, divider, report type title.
 */
const ReportHeader = ({ reportTitle = "SALT SPRAY REPORT" }) => {
  return (
    <div className="report-header">
      <img
        className="report-logo"
        src="https://ik.imagekit.io/vpofwrsgy/img/artech%20logo.jpg"
        alt="Artek Logo"
        crossOrigin="anonymous"
      />
      <div className="report-company-name">Artek Surfin Chemicals Limited</div>
      <div className="report-address">
        &ldquo;SURFIN CENTRE&rdquo; C-185/1, NARAINA INDUSTRIAL AREA,<br />
        PHASE-1, NEW DELHI- 110028<br />
        PH.:011- 45680000 (30 Lines)
      </div>
      <hr className="report-divider" />
      <div className="report-type-title">{reportTitle}</div>
    </div>
  );
};

export default ReportHeader;
