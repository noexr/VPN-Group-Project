from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = "CCCY221_VPN_Group_Project/CCCY221_VPN_Group_Project_Article.docx"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(10)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RGBColor(46, 116, 181) if level < 3 else RGBColor(31, 77, 120)
    return p


def add_para(doc, text, style=None, bold_prefix=None):
    p = doc.add_paragraph(style=style)
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        r.bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p


def add_bullets(doc, items):
    for item in items:
        add_para(doc, item, style="List Bullet")


def add_numbered(doc, items):
    for item in items:
        add_para(doc, item, style="List Number")


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(1)
section.bottom_margin = Inches(1)
section.left_margin = Inches(1)
section.right_margin = Inches(1)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(11)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.10

for style_name, size, color in [
    ("Heading 1", 16, RGBColor(46, 116, 181)),
    ("Heading 2", 13, RGBColor(46, 116, 181)),
    ("Heading 3", 12, RGBColor(31, 77, 120)),
]:
    style = styles[style_name]
    style.font.name = "Calibri"
    style.font.size = Pt(size)
    style.font.color.rgb = color
    style.paragraph_format.space_before = Pt(12 if style_name != "Heading 1" else 16)
    style.paragraph_format.space_after = Pt(6)

title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run("Virtual Private Networks (VPN)")
run.bold = True
run.font.name = "Calibri"
run.font.size = Pt(22)
run.font.color.rgb = RGBColor(31, 77, 120)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle.add_run("CCCY 221: Cybersecurity Fundamentals | Semester 2, 2024").italic = True

meta = doc.add_table(rows=4, cols=2)
meta.alignment = WD_TABLE_ALIGNMENT.CENTER
meta.autofit = False
for row in meta.rows:
    row.cells[0].width = Inches(1.7)
    row.cells[1].width = Inches(4.8)
for label, value in [
    ("Topic", "Virtual Private Networks (VPN)"),
    ("Lecture", "Data Encryption Protocols"),
    ("Students", "1. Nasser Alqarni   2. Aseel Aldawas   3. Albaraa Alsaab"),
    ("Submission", "Group Project Article"),
]:
    cells = meta.add_row().cells if False else None
for i, (label, value) in enumerate([
    ("Topic", "Virtual Private Networks (VPN)"),
    ("Lecture", "Data Encryption Protocols"),
    ("Students", "1. Nasser Alqarni   2. Aseel Aldawas   3. Albaraa Alsaab"),
    ("Submission", "Group Project Article"),
]):
    set_cell_text(meta.rows[i].cells[0], label, bold=True)
    set_cell_text(meta.rows[i].cells[1], value)
    set_cell_shading(meta.rows[i].cells[0], "F2F4F7")

doc.add_paragraph()

add_heading(doc, "Outline", 1)
add_numbered(doc, [
    "Introduction: why VPNs matter for secure communication over public networks.",
    "How VPNs work: tunneling, encryption, authentication, and key exchange.",
    "Main VPN technologies: IPsec VPNs, SSL/TLS VPNs, and modern remote-access VPNs.",
    "Security benefits: confidentiality, integrity, access control, and safer remote work.",
    "Risks and limitations: weak authentication, endpoint compromise, misconfiguration, and logging concerns.",
    "Best practices: strong cryptography, MFA, patching, monitoring, and least privilege.",
    "Conclusion: VPNs are useful controls, but they must be managed as part of a broader security program.",
])

add_heading(doc, "Introduction", 1)
add_para(doc, "A Virtual Private Network (VPN) is a security technology that creates a protected communication channel over an untrusted network such as the Internet. Instead of sending data directly in plain form, a VPN encapsulates traffic inside a secure tunnel and applies cryptographic protections so that outsiders cannot easily read, change, or impersonate the communication. This makes VPNs especially important for remote workers, students, branch offices, cloud access, and organizations that need to protect sensitive information while using public infrastructure.")
add_para(doc, "The main thesis of this article is that VPNs are valuable cybersecurity tools because they provide confidentiality, integrity, authentication, and controlled access across insecure networks; however, they are not complete security solutions by themselves. A VPN can reduce exposure, but its real security depends on strong protocols, correct configuration, secure endpoints, multi-factor authentication, monitoring, and careful access policies.")

doc.add_page_break()
add_heading(doc, "Body", 1)
add_heading(doc, "Key Terms", 2)
terms = doc.add_table(rows=1, cols=2)
terms.alignment = WD_TABLE_ALIGNMENT.CENTER
terms.autofit = False
terms.rows[0].cells[0].width = Inches(1.8)
terms.rows[0].cells[1].width = Inches(4.7)
set_cell_text(terms.rows[0].cells[0], "Term", True)
set_cell_text(terms.rows[0].cells[1], "Meaning", True)
set_cell_shading(terms.rows[0].cells[0], "F2F4F7")
set_cell_shading(terms.rows[0].cells[1], "F2F4F7")
for term, meaning in [
    ("Tunnel", "A logical protected path that carries private traffic across a public or shared network."),
    ("Encryption", "A process that transforms readable data into unreadable ciphertext using cryptographic keys."),
    ("Authentication", "A method for proving that a user, device, or server is who it claims to be."),
    ("Integrity", "Assurance that data has not been changed without detection during transmission."),
    ("Key exchange", "A protocol process that lets two parties agree on cryptographic keys securely."),
]:
    row = terms.add_row().cells
    set_cell_text(row[0], term, True)
    set_cell_text(row[1], meaning)

add_heading(doc, "How VPNs Work", 2)
add_para(doc, "A VPN works by combining tunneling with cryptography. First, the VPN client and VPN gateway authenticate each other. After authentication, they negotiate cryptographic parameters and keys. Once the tunnel is established, traffic from the user or site is encapsulated and protected before it travels through the public network. The receiving VPN device then verifies and decrypts the traffic and forwards it to the intended internal resource.")
add_para(doc, "In IPsec VPNs, the Internet Key Exchange (IKE) protocol is commonly used to establish and maintain Security Associations, which define the cryptographic algorithms and keys used to protect traffic [1]. NIST describes IPsec as a network-layer security framework that can protect communications over IP networks and help organizations reduce risks when transmitting sensitive information [2]. This makes IPsec useful for site-to-site tunnels and managed remote-access deployments.")
add_para(doc, "SSL/TLS VPNs operate differently. They commonly use the security mechanisms associated with web traffic, allowing users to connect through a browser or a lightweight client. NIST notes that SSL VPNs can support access to web applications, client/server applications, and internal network connectivity while often requiring less client-side configuration [3]. Modern TLS, standardized in TLS 1.3, improves security and performance by simplifying older protocol choices and protecting more of the handshake [4].")

add_heading(doc, "Types of VPNs", 2)
add_bullets(doc, [
    "Remote-access VPN: connects an individual user, such as an employee or student, to an organization's private network from outside the physical campus.",
    "Site-to-site VPN: connects two networks, such as a main office and branch office, so that systems can communicate as if they were on one private network.",
    "Clientless SSL VPN: gives browser-based access to selected web applications without requiring a full VPN client.",
    "Full-tunnel VPN: routes all user traffic through the VPN gateway, which increases organizational control but can add latency and gateway load.",
    "Split-tunnel VPN: routes only selected traffic through the VPN while other Internet traffic goes directly to the Internet; this can improve performance but requires careful risk management.",
])

add_heading(doc, "Security Benefits", 2)
add_para(doc, "The first benefit of VPNs is confidentiality. Encryption helps prevent attackers on public Wi-Fi, compromised local networks, or Internet transit paths from reading sensitive data. The second benefit is integrity: VPN protocols can detect unauthorized changes to traffic, which helps defend against tampering. The third benefit is authentication. A properly configured VPN verifies users and devices before allowing access, reducing the chance that unauthorized parties can reach internal services.")
add_para(doc, "VPNs also support access control. Instead of exposing internal systems directly to the Internet, an organization can require users to connect through a VPN gateway. The gateway can enforce policies such as user group permissions, device checks, time-based rules, and logging. For organizations with remote workers, this can provide a controlled path to internal resources while keeping those resources hidden from general Internet scanning.")

add_heading(doc, "Risks and Limitations", 2)
add_para(doc, "VPNs do not automatically make a system safe. If an attacker steals a user's password and the VPN does not require strong multi-factor authentication, the attacker may gain the same network access as the legitimate user. NIST's digital identity guidance explains that stronger authentication assurance levels require proof of control of distinct authentication factors, and phishing-resistant options become especially important at higher assurance levels [5]. Therefore, VPN accounts should not rely on passwords alone.")
add_para(doc, "Another limitation is endpoint security. A VPN protects the connection, but it does not guarantee that the user's laptop or phone is free from malware. If a compromised device connects to the VPN, the encrypted tunnel may become a trusted path for an attacker. Misconfiguration is also a major risk: weak algorithms, outdated VPN appliances, excessive user privileges, poor certificate management, and unmonitored logs can all reduce the value of the VPN.")
add_para(doc, "Privacy must also be considered. A VPN provider or organizational gateway can often see metadata about connections and may log user activity. For personal VPN services, users must evaluate the provider's trustworthiness. For enterprise VPNs, organizations should define clear logging, retention, and monitoring policies so that security goals are balanced with privacy expectations.")

add_heading(doc, "Best Practices for Secure VPN Deployment", 2)
add_bullets(doc, [
    "Use modern, well-reviewed protocols and avoid outdated or weak cryptographic options.",
    "Require multi-factor authentication, preferably phishing-resistant authentication for high-risk access.",
    "Patch VPN gateways quickly because externally reachable VPN appliances are attractive targets.",
    "Apply least privilege so VPN users can access only the systems needed for their roles.",
    "Monitor VPN logs for unusual locations, impossible travel, repeated failures, and abnormal data transfer.",
    "Use device security checks where appropriate, such as endpoint protection, disk encryption, and operating-system update status.",
    "Separate administrative VPN access from normal user access and protect administrator accounts with stricter controls.",
])

add_heading(doc, "Short Example Scenario", 2)
add_para(doc, "Consider a university employee who needs to access an internal grading system from home. Without a VPN, exposing the grading system directly to the Internet would increase the attack surface. With a VPN, the employee first authenticates to the VPN gateway. The gateway checks the user's identity, applies MFA, creates an encrypted tunnel, and then permits access only to approved internal systems. This design does not remove all risk, but it significantly reduces exposure compared with publishing sensitive systems directly online.")

add_heading(doc, "Conclusion", 1)
add_para(doc, "VPNs are an important part of cybersecurity because they protect communication over networks that cannot be fully trusted. They use tunneling, encryption, authentication, and key exchange to provide confidentiality, integrity, and controlled access. IPsec VPNs are strong choices for network-layer protection and site-to-site connectivity, while SSL/TLS VPNs can provide flexible remote access for users and applications.")
add_para(doc, "At the same time, a VPN should not be treated as a magic shield. Its security depends on the surrounding controls: strong authentication, secure endpoints, patched gateways, least-privilege access, monitoring, and good policy. When deployed carefully, VPNs help organizations support remote connectivity while reducing the risks of sending sensitive data across public networks.")

add_heading(doc, "Presentation Plan for 10 Minutes", 1)
plan = doc.add_table(rows=1, cols=3)
plan.alignment = WD_TABLE_ALIGNMENT.CENTER
headers = ["Time", "Speaker", "Main Points"]
for i, h in enumerate(headers):
    set_cell_text(plan.rows[0].cells[i], h, True)
    set_cell_shading(plan.rows[0].cells[i], "F2F4F7")
for time, speaker, points in [
    ("0:00-1:00", "Nasser Alqarni", "Introduce VPNs, why they matter, and the article thesis."),
    ("1:00-3:30", "Nasser Alqarni", "Explain tunneling, encryption, authentication, and key exchange."),
    ("3:30-6:30", "Aseel Aldawas", "Compare remote-access, site-to-site, IPsec, and SSL/TLS VPNs."),
    ("6:30-8:30", "Albaraa Alsaab", "Discuss benefits, risks, and limitations with examples."),
    ("8:30-10:00", "Albaraa Alsaab", "Give best practices, conclusion, and prepare for questions."),
]:
    row = plan.add_row().cells
    set_cell_text(row[0], time)
    set_cell_text(row[1], speaker)
    set_cell_text(row[2], points)

add_heading(doc, "Suggested Q&A Answers", 2)
add_bullets(doc, [
    "Question: Does a VPN stop all cyberattacks? Answer: No. It protects communication and access, but endpoint security and authentication are still required.",
    "Question: Which is better, IPsec or SSL/TLS VPN? Answer: It depends on the use case. IPsec is strong for network-layer and site-to-site protection, while SSL/TLS VPNs are often easier for remote web-based access.",
    "Question: Why is MFA important for VPNs? Answer: Because stolen passwords are common; MFA makes it harder for attackers to use stolen credentials.",
])

add_heading(doc, "References", 1)
refs = [
    "[1] C. Kaufman, P. Hoffman, Y. Nir, P. Eronen, and T. Kivinen, \"Internet Key Exchange Protocol Version 2 (IKEv2),\" IETF RFC 7296, Oct. 2014. [Online]. Available: https://datatracker.ietf.org/doc/html/rfc7296",
    "[2] E. Barker, Q. Dang, S. Frankel, K. Scarfone, and P. Wouters, \"Guide to IPsec VPNs,\" NIST Special Publication 800-77 Rev. 1, Jun. 2020. [Online]. Available: https://csrc.nist.gov/pubs/sp/800/77/r1/final",
    "[3] S. Frankel, P. Hoffman, A. Orebaugh, and R. Park, \"Guide to SSL VPNs,\" NIST Special Publication 800-113, Jul. 2008. [Online]. Available: https://csrc.nist.gov/pubs/sp/800/113/final",
    "[4] E. Rescorla, \"The Transport Layer Security (TLS) Protocol Version 1.3,\" IETF RFC 8446, Aug. 2018. [Online]. Available: https://datatracker.ietf.org/doc/html/rfc8446",
    "[5] National Institute of Standards and Technology, \"Digital Identity Guidelines: Authentication and Authenticator Management,\" NIST Special Publication 800-63B, Aug. 2025. [Online]. Available: https://pages.nist.gov/800-63-4/sp800-63b.html",
]
for ref in refs:
    p = add_para(doc, ref)
    p.paragraph_format.left_indent = Inches(0.3)
    p.paragraph_format.first_line_indent = Inches(-0.3)

footer = section.footer.paragraphs[0]
footer.text = "CCCY 221 Group Project - Virtual Private Networks (VPN)"
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
for run in footer.runs:
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(89, 89, 89)

doc.save(OUT)
print(OUT)
