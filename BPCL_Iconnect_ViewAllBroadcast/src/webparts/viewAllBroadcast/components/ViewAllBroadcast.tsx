import * as React from 'react';
import { useState, useEffect } from "react";
import 'bootstrap/dist/css/bootstrap.min.css';
import 'bootstrap-icons/font/bootstrap-icons.css';
import styles from './ViewAllBroadcast.module.scss';
import type { IViewAllBroadcastProps } from './IViewAllBroadcastProps';
import { Row, Col, Card, Button, CardBody, Modal,Carousel,Badge, Accordion,Form,Pagination  } from 'react-bootstrap';
import { Swiper, SwiperSlide } from 'swiper/react';
import { Autoplay ,Pagination as SwiperPagination} from 'swiper/modules';
import 'swiper/css';
import 'swiper/css/pagination';
import '@fontsource/inter';             
import '@fontsource/inter/500.css';
import '@fontsource/inter/600.css';
import '@fontsource/inter/700.css';

import "@pnp/sp/site-users/web";
import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/behaviors/spfx";

import CorpCommunicationService, { INewsCard } from "../components/CorpCommunicationService";


const ViewAllBroadcast: React.FC<IViewAllBroadcastProps> = (props) => {

  const [show, setShow] = useState<boolean>(false);
  const handleClose = (): void => setShow(false);

  // ==================Start Of Code ==============//
  //const CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/qa-corporate-publishing-hub";
  // Get current site URL
const currentUrl = window.location.href.toLowerCase();
 
// Decide CPH URL based on environment
let CPH_SITE_URL = "";

if (currentUrl.includes("/dev-") || currentUrl.includes("dev-")) {
  CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/dev-corporate-publishing-hub";
} else if (currentUrl.includes("/qa-") || currentUrl.includes("qa-")) {
  CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/qa-corporate-publishing-hub";
} else {
  CPH_SITE_URL = "https://bharatpetroleum.sharepoint.com/sites/iconnect-corporate-publishing-hub"; 
} 
  const sp: SPFI = React.useMemo(() => {
      return spfi(CPH_SITE_URL)
        .using(SPFx(props.context));
    }, [props.context]);

  const service = React.useMemo(() => {
  return new CorpCommunicationService(sp, props.context);
}, [sp, props.context]);

  const [topNews, setTopNews] = useState<INewsCard[]>([]);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const itemsPerPage = 16;
  const [pageLastIds, setPageLastIds] = useState<{ [key: number]: number }>({});
 
  // ================= SEARCH STATES =================
  const [dateType, setDateType] = useState<"publish" | "news">("publish");
  const [selectedYear, setSelectedYear] = useState<number>(new Date().getFullYear());
  const [selectedMonth, setSelectedMonth] = useState<string>("");
  const [selectedDay, setSelectedDay] = useState<string>("");
  const [orgType, setOrgType] = useState<"DL" | "SBU">("DL");

  const [filteredCards, setFilteredCards] = useState<INewsCard[]>([]);
  // ==========   for preview   ====================
  const [selectedItem, setSelectedItem] = useState<INewsCard | null>(null);
  const handleShow = (item: INewsCard):void => {
      setSelectedItem(item);
      setShow(true);
    };

  // ====================== for broadcast icon
  const [iconMap, setIconMap] = useState<{ [key: string]: string }>({});

useEffect((): void => {

  const loadData = async (): Promise<void> => {
    try {
      const icons = await service.getBroadcastIcons();
      console.log("Icons from library:", icons);

      setIconMap(icons);

      const top = await service.getTopBroadcast();
      setTopNews(top);
    
      const result = await service.getAllBroadcast(1, itemsPerPage);

     // setNewsCards(result.items);
      setFilteredCards(result.items);
     setPageLastIds({ 1: result.lastId ?? 0 });

    } catch (error) {
      console.error("Error loading broadcast data:", error);
    }
  };

  loadData().catch((error) => {
    console.error("Unhandled loadData error:", error);
  });

}, []);


    const currentYear = new Date().getFullYear();
    const years = [currentYear, currentYear - 1];
   
    const months = [
      "January", "February", "March", "April",
      "May", "June", "July", "August",
      "September", "October", "November", "December"
    ];

    const getDaysInMonth = (year: number, month: number) : number => {
      return new Date(year, month + 1, 0).getDate();
    };

    const daysInSelectedMonth = selectedMonth
    ? Array.from(
        { length: getDaysInMonth(selectedYear, months.indexOf(selectedMonth)) },
        (_, i) => i + 1
      )
    : [];
 
      // ===== PAGINATION CONFIG =====

// ===== PAGE CHANGE =====
const handlePageChange = async (page: number): Promise<void> => {

  let lastIdForPage: number | undefined = undefined;

  if (page > 1) {
    lastIdForPage = pageLastIds[page - 1];
  }

  const result = await service.getAllBroadcast(page, itemsPerPage, lastIdForPage);

 // setNewsCards(result.items);
  setFilteredCards(result.items);

  setPageLastIds(prev => ({
    ...prev,
    [page]: result.lastId ?? 0
  }));

  setCurrentPage(page);
};
const goToPage = async (page: number): Promise<void> => {
  if (page < 1) return;
  await handlePageChange(page);
};



//===== CURRENT ITEMS =====

const dataSource = filteredCards;
const currentItems = filteredCards;

// ===== PAGINATION PAGE NUMBERS =====
//11 const startPage = currentPage <= Math.floor(pagesToShow / 2)  ? 1: currentPage - Math.floor(pagesToShow / 2);

//const pages = Array.from({ length: pagesToShow }, (_, i) => startPage + i); 11March
const pages = Object.keys(pageLastIds).map(Number);

 
const handleSearch = async (e: React.FormEvent): Promise<void> => {
  e.preventDefault();

  try {
    const result = await service.searchBroadcast(
      selectedYear,
      selectedMonth || undefined,
      selectedDay ? Number(selectedDay) : undefined,
      dateType,
      orgType,
      1,   // pageNumber
      16   // pageSize
    );

    setFilteredCards(result.items);
    setCurrentPage(1);
    setPageLastIds({ 1: result.lastId ?? 0 });

  } catch (error) {
    console.error("Search error", error);
  }
};




const handleReset = async (): Promise<void> => {
  setDateType("publish");
  setSelectedYear(currentYear);
  setSelectedMonth("");
  setSelectedDay("");
  setOrgType("DL");

  const result: { items: INewsCard[]; lastId?: number } = await service.getAllBroadcast(1, itemsPerPage);

  setFilteredCards(result.items);
  setCurrentPage(1);
  setPageLastIds({ 1: result.lastId ?? 0 });
};

const getCleanDescription = (html?: string): string => {
  if (!html) return "";

  return html
    .replace(/<div[^>]*>/gi, "")
    .replace(/<\/div>/gi, "")
    .replace(/class="ExternalClass[^"]*"/gi, "");
};



  return (
    <div className={styles.viewAllBroadcast}>

      {/* ------------------ Swiper Slider ------------------ */}
      <div className={styles.swiperContainer}>
        <h2 className={`${styles.pageTitle} mb-4`}>View All Broadcasts</h2>
        <Swiper
        //  modules={[Pagination, Autoplay]}
          modules={[Autoplay,SwiperPagination]}
          spaceBetween={30}
          slidesPerView={1}
          pagination={{ clickable: true }}
          
          autoplay={{ delay: 2500, disableOnInteraction: false }}
          loop={true}
          breakpoints={{
            576: { slidesPerView: 1 },
            768: { slidesPerView: 2 },
            992: { slidesPerView: 3 }
          }}
          className="w-100"
        >
        {topNews.map((item) => (
            <SwiperSlide key={item.id}>
               <Card className={styles.broadcastWrapper} onClick={() => handleShow(item)} style={{ cursor: "pointer" }}>
                <Card.Body className="d-flex align-items-center gap-4 text-start">

                  {/* Icon remains same */}
                  {(() => {
                              const iconUrl =
                                iconMap[item.broadcastType?.trim().toLowerCase() || ""];

                              return iconUrl ? (
                                <img
                                  src={iconUrl}
                                  alt="icon"
                                  className={styles.broadcastIcon}
                                  height={46}
                                  width={46}
                                />
                              ) : (
                               <i className={`${styles.broadcastIcon} bi bi-megaphone-fill`} />
                              );
                            })()}

                  <div className="w-100">
                    <Card.Text className={styles.broadcastDescription}>
                      {item.title}
                    </Card.Text>

                    {/* Optional: show date */}
                    {/* <small className="text-muted">
                      {item.date}
                    </small> */}

                    {/* Optional: show Broadcast Type badge */}
                    {/* {item.broadcastType && (
                      <div className="mt-2">
                        <Badge bg="secondary">
                          {item.broadcastType}
                        </Badge>
                      </div>
                    )} */}
                  </div>

                </Card.Body>
              </Card>
            </SwiperSlide>
          ))}
        </Swiper>
      </div>

      {/* ------------------ Cards Section ------------------ */}
          <div className="p-md-5 p-2">

  {/* Header */}
  <div className="d-flex justify-content-between align-items-center mb-3">
    <h5 className={styles.title}>Explore More Broadcasts</h5>
  </div>

  {/* ================= ACCORDION ================= */}
  <Accordion className="mb-4 mt-3">
    <Accordion.Item eventKey="0">
      <Accordion.Header>Search by</Accordion.Header>
      <Accordion.Body className="p-4">

        <Form onSubmit={handleSearch}>
          <Row className="g-3">

            {/* Row 1: Date Type */}
            <Col xs={12}>
              <div className="d-flex justify-content-center gap-4">
                <Form.Check
                  type="radio"
                  name="dateType"
                  label="Date of Publishing"
                  checked={dateType === "publish"}
                  onChange={() => setDateType("publish")}
                />
                <Form.Check
                  type="radio"
                  name="dateType"
                  label="Date of News"
                  checked={dateType === "news"}
                  onChange={() => setDateType("news")}
                />
              </div>
            </Col>

            {/* Row 2: Date Dropdowns */}
            <Col xs={12}>
              <div className="d-flex justify-content-center gap-3">
                <Form.Select
                  className="w-auto"
                  value={selectedYear}
                  onChange={(e) => setSelectedYear(Number(e.target.value))}
                >
                  {years.map((y) => (
                    <option key={y} value={y}>{y}</option>
                  ))}
                </Form.Select>

                <Form.Select
                  className="w-auto"
                  value={selectedMonth}
                  onChange={(e) => setSelectedMonth(e.target.value)}
                >
                  <option value="">Month</option>
                  {months.map((m) => (
                    <option key={m} value={m}>{m}</option>
                  ))}
                </Form.Select>

                <Form.Select
                  className="w-auto"
                  value={selectedDay}
                  onChange={(e) => setSelectedDay(e.target.value)}
                  disabled={!selectedMonth}
                >
                  <option value="">Day</option>
                  {daysInSelectedMonth.map((d) => (
                    <option key={d} value={d}>{d}</option>
                  ))}
                </Form.Select>
              </div>
            </Col>

            {/* Row 3: Organization */}
            <Col xs={12} className="d-none">
              <div className="d-flex justify-content-center gap-4">
                <Form.Check
                  type="radio"
                  name="orgType"
                  label="DL"
                  checked={orgType === "DL"}
                  onChange={() => setOrgType("DL")}
                />
                <Form.Check
                  type="radio"
                  name="orgType"
                  label="SBU"
                  checked={orgType === "SBU"}
                  onChange={() => setOrgType("SBU")}
                />
              </div>
            </Col>

            {/* Row 4: Buttons */}
            <Col xs={12}>
              <div className="d-flex justify-content-center gap-3">
                <Button className={styles.primaryBtn} type="submit">
                  Search
                </Button>
                <Button
                  className={styles.primaryOutlineBtn}
                  type="button"
                  onClick={handleReset}
                >
                  Reset
                </Button>
              </div>
            </Col>

          </Row>
        </Form>

      </Accordion.Body>
    </Accordion.Item>
  </Accordion>

  {/* ================= CARDS SECTION ================= */}

  {dataSource.length === 0 ? (
    <div className="text-center py-5">
      <h6 className="text-muted">No records available</h6>
    </div>
  ) : (
    <Row className="mb-4 g-4">
      {currentItems.map((item) => (
      
        <Col md={3} key={item.id}>
         <Card className={styles.cardiconBroadcast} onClick={() => handleShow(item)}>
            <CardBody className="d-flex flex-column">

              <div className="d-flex justify-content-between align-items-center">
                <div className={styles.cardiconBg}>
               
                            {(() => {
                              const iconUrl =
                                iconMap[item.broadcastType?.trim().toLowerCase() || ""];

                              return iconUrl ? (
                                <img
                                  src={iconUrl}
                                  alt="icon"
                                  className={styles.broadcastIconcard}
                                  height={30}
                                  width={30}
                                />
                              ) : (
                               <i className={`${styles.broadcastIconcard} bi bi-megaphone-fill`} />
                              );
                            })()}
                         

                </div>
                <div className="text-muted">{item.date}</div>
              </div>

              <div
                className={styles.cardbroadcastTitle}
                title={item.title}
              >
                {item.title}
              </div>

              <div className="mt-auto">
                {item.broadcastType && (
                  <Badge bg="secondary" className={styles.categoryBadge}>
                    {item.broadcastType}
                  </Badge>
                )}
              </div>

            </CardBody>
          </Card>
        </Col>
      ))}
    </Row>
  )}

  {/* ================= PAGINATION ================= */}

  {dataSource.length > 0 && (
  <div className={styles.tableFooter}>

    <div className={styles.entriesInfo}>
       {/* Showing {(currentPage - 1) * itemsPerPage + 1}-{(currentPage - 1) * itemsPerPage + currentItems.length} */}
      Showing {currentItems.length ? (currentPage - 1) * itemsPerPage + 1 : 0}-{(currentPage - 1) * itemsPerPage + currentItems.length}
    </div>

    <Pagination size="sm" className={styles.customPagination}>

      <Pagination.Prev
        disabled={currentPage === 1}
        onClick={() => goToPage(currentPage - 1)}
      />

      {pages.map((page) => (
        <Pagination.Item
          key={page}
          active={page === currentPage}
          onClick={() => goToPage(page)}
        >
          {page}
        </Pagination.Item>
      ))}

      <Pagination.Next
        // disabled={!pageLastIds[currentPage]}
         disabled={currentItems.length < itemsPerPage}
        onClick={() => goToPage(currentPage + 1)}
      />

    </Pagination>

  </div>
)}

</div>
     {/* -----------------------------modal section---------------------------- */}

     <Modal show={show} onHide={handleClose} size="lg" centered style={{ zIndex: 9999 }}>
        <Modal.Header closeButton>
          <Modal.Title className={styles.pageModalTitle}>
            {selectedItem?.title}
          </Modal.Title>
      </Modal.Header>

  <Modal.Body className={`p-3 ${styles.modalBody}`}>
    <div className="container-fluid p-2">
      <div className="row g-0">

        {/* LEFT SIDE — IMAGE SLIDER */}
      <div className="col-md-12 col-12">
        {selectedItem?.attachments?.filter(file =>
          file.FileName.match(/\.(jpg|jpeg|png|gif)$/i)
        ).length ? (
          <Carousel  className={styles.modalCarousel}  
            interval={3000}
            controls
            indicators={false}
            pause="hover"
            nextIcon={
              <span
                className="carousel-control-next-icon"
                style={{ filter: "invert(1)" }}
              />
            }
            prevIcon={
              <span
                className="carousel-control-prev-icon"
                style={{ filter: "invert(1)" }}
              />
            }
          >
            {selectedItem.attachments
              .filter(file =>
                file.FileName.match(/\.(jpg|jpeg|png|gif)$/i)
              )
              .map((img, index) => (
                <Carousel.Item key={index}>
                  <img
                    className="d-block w-100"
                    src={img.ServerRelativeUrl}
                    alt={img.FileName}
                    style={{
                      height: "auto",
                      width: "100%",
                      objectFit: "scale-down",
                      display: "block",
                      margin: "0 auto",
                    }}
                  />
                </Carousel.Item>
              ))}
          </Carousel>

        ) : null

          // if no IMAGE
          // <p className='text-center mt-3'>
          //     No image attachments found.
          //     </p>
       

        }

      </div>

        {/* RIGHT SIDE — DESCRIPTION + DOCUMENTS */}
        <div className="col p-3 d-flex flex-column justify-content-start">
             <div
                className={`${styles.previewDesc} mt-0 mb-2`}
                dangerouslySetInnerHTML={{
                  __html: getCleanDescription(selectedItem?.description),
                }}
              />
              {/* Document Attachments */}
              {selectedItem?.attachments
                ?.filter(file =>
                  !file.FileName.match(/\.(jpg|jpeg|png|gif)$/i)
                )
                .map((doc, index) => (
                  <div
                    key={index}
                    className={`${styles.attachmentItem} p-1 border rounded mb-2 mt-3`}
                  >
                    <i className="bi bi-file-earmark-text me-2" />
                    <a
                      href={doc.ServerRelativeUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="text-secondary text-decoration-none"
                    >
                      {doc.FileName}
                    </a>
                  </div>
                ))}
            </div>

          </div>
        </div>
      </Modal.Body>

      {/* <Modal.Footer>
        <Button
          className={`${styles.primaryOutlineBtn} btn`}
          onClick={handleClose}
        >
          Close
        </Button>
      </Modal.Footer> */}
    </Modal>
    </div>
  );
};

export default ViewAllBroadcast;
