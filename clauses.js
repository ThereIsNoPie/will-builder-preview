/*
 * SAMPLE code library.
 *
 * These clauses are illustrative wording written for this prototype. They are
 * NOT the office's precedents and have not been settled by a lawyer. Replace
 * them with the real precedent bank (Codes tab > Import, or edit this file).
 *
 * Text conventions: one paragraph per line; "* " = sub-paragraph (a);
 * "** " = sub-sub-paragraph (i); [Square brackets] = field to fill in.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.WILL_DEFAULT_LIBRARY = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  var RESIDUE = 'I give the rest of my estate, after payment of my debts, funeral expenses and the costs of administering my estate ("my residuary estate")';
  var ATTEST_END = "in the presence of both of us, both being present at the same time, and attested by us in the presence of the testator and of each other.";
  var READ_OVER = "when the testator appeared to understand and approve its contents, ";

  return [
    { code: "REV1", category: "Revocation", title: "Revocation",
      text: "I revoke all former wills and testamentary dispositions made by me." },
    { code: "REV2", category: "Revocation", title: "Revocation - overseas will preserved",
      text: "I revoke all former wills and testamentary dispositions made by me, other than my will dated [Date of overseas will] which deals only with my property in [Country]. This will does not deal with that property." },

    { code: "EXE1", category: "Executors", title: "Executor - Public Trustee",
      text: "I appoint the Public Trustee of South Australia to be the executor and trustee of this will." },
    { code: "EXE2", category: "Executors", title: "Executor - one person",
      text: "I appoint [Executor name] of [Executor address] to be the executor and trustee of this will." },
    { code: "EXE3", category: "Executors", title: "Executors - two people jointly",
      text: "I appoint [First executor name] of [First executor address] and [Second executor name] of [Second executor address] to be the executors and trustees of this will." },
    { code: "EXE4", category: "Executors", title: "Substitute executor",
      text: "If [Executor name] dies before me, or is unwilling or unable to act as executor and trustee, I appoint [Substitute executor name] of [Substitute executor address] to be the executor and trustee of this will instead." },
    { code: "EXE5", category: "Executors", title: "Substitute executor - Public Trustee",
      text: "If no person appointed above is willing and able to act, I appoint the Public Trustee of South Australia to be the executor and trustee of this will." },
    { code: "COM1", category: "Executors", title: "Public Trustee commission and fees",
      text: "I acknowledge that the Public Trustee is entitled to charge commission and fees for acting as executor and trustee of this will at the rates applying under the Public Trustee Act 1995 (SA) from time to time." },

    { code: "DEF1", category: "Definitions", title: "Definitions",
      text: 'In this will:\n* "my trustee" means the executor and trustee, or the executors and trustees, of this will for the time being;\n* "my estate" means all of my property of every kind, wherever it is located, that I am able to dispose of by will; and\n* a person "survives me" only if that person is alive thirty (30) days after my death.' },
    { code: "SUR1", category: "Definitions", title: "Survivorship - 30 days",
      text: "A gift in this will to a person takes effect only if that person survives me by thirty (30) days." },

    { code: "FUN1", category: "Funeral", title: "Cremation",
      text: "I wish my body to be cremated and my ashes to be [Wishes for ashes]." },
    { code: "FUN2", category: "Funeral", title: "Burial",
      text: "I wish my body to be buried at [Cemetery or place of burial]." },
    { code: "FUN3", category: "Funeral", title: "Funeral wishes - general",
      text: "I wish my funeral to be arranged as follows: [Funeral wishes]. I record these wishes for the guidance of my trustee and do not intend them to be legally binding." },

    { code: "GUA1", category: "Guardianship", title: "Guardian of minor children",
      text: "If my children's other parent has died before me, or dies before all of my children have reached the age of eighteen (18) years, I appoint [Guardian name] of [Guardian address] to be the guardian of my children who are then under that age." },

    { code: "GIF1", category: "Specific gifts", title: "Gift of a specific item",
      text: "I give my [Description of item] to [Beneficiary name] of [Beneficiary address]." },
    { code: "GIF2", category: "Specific gifts", title: "Gift of real property",
      text: "I give my property at [Property address] to [Beneficiary name] of [Beneficiary address], free of any mortgage or charge secured on it, which is to be paid from my residuary estate." },
    { code: "GIF3", category: "Specific gifts", title: "Gift of motor vehicle",
      text: "I give any motor vehicle that I own at my death to [Beneficiary name] of [Beneficiary address]." },
    { code: "GIF4", category: "Specific gifts", title: "Personal and household effects",
      text: "I give all of my personal belongings, furniture and household contents to [Beneficiary name] of [Beneficiary address]." },
    { code: "GIF5", category: "Specific gifts", title: "Personal effects - list of wishes",
      text: "I give my personal belongings, furniture and household contents to my trustee, and I ask my trustee (without creating any binding trust or obligation) to distribute them in accordance with any written list of my wishes that I leave with this will. Anything not dealt with in that way forms part of my residuary estate." },
    { code: "GIF6", category: "Specific gifts", title: "Substitute beneficiary",
      text: "If [Beneficiary name] does not survive me, the gift to that person in this will is instead to pass to [Substitute beneficiary name] of [Substitute beneficiary address]." },
    { code: "PET1", category: "Specific gifts", title: "Pets",
      text: "I give any pets that I own at my death to [Carer name] of [Carer address], together with the sum of $[Amount] to help with the cost of their care." },

    { code: "LEG1", category: "Cash gifts", title: "Cash gift to one person",
      text: "I give the sum of $[Amount] to [Beneficiary name] of [Beneficiary address]." },
    { code: "LEG2", category: "Cash gifts", title: "Cash gifts to several people",
      text: "I give the following sums of money:\n* $[Amount 1] to [Beneficiary 1 name] of [Beneficiary 1 address];\n* $[Amount 2] to [Beneficiary 2 name] of [Beneficiary 2 address]; and\n* $[Amount 3] to [Beneficiary 3 name] of [Beneficiary 3 address]." },
    { code: "LEG3", category: "Cash gifts", title: "Cash gift to a charity",
      text: "I give the sum of $[Amount] to [Charity name] (ABN [Charity ABN]) for its general purposes. The receipt of the treasurer, secretary or other authorised officer of the charity is a sufficient discharge to my trustee." },

    { code: "RES1", category: "Residue", title: "Residue to one person",
      text: RESIDUE + " to [Beneficiary name] of [Beneficiary address]." },
    { code: "RES2", category: "Residue", title: "Residue to partner, then children",
      text: RESIDUE + ":\n* to my [Relationship] [Partner name], if [Partner name] survives me; but\n* if [Partner name] does not survive me, to those of my children who survive me and, if more than one, in equal shares." },
    { code: "RES3", category: "Residue", title: "Residue to children equally, with substitution",
      text: RESIDUE + " to those of my children who survive me and, if more than one, in equal shares.\nIf a child of mine dies before me leaving children who survive me, those children take, in equal shares, the share their parent would otherwise have taken." },
    { code: "RES4", category: "Residue", title: "Residue in percentage shares",
      text: RESIDUE + " in the following shares:\n* [Share 1] per cent to [Beneficiary 1 name] of [Beneficiary 1 address];\n* [Share 2] per cent to [Beneficiary 2 name] of [Beneficiary 2 address]; and\n* [Share 3] per cent to [Beneficiary 3 name] of [Beneficiary 3 address].\nIf any of those persons does not survive me, that person's share is to be divided among the others in proportion to their shares." },
    { code: "RES5", category: "Residue", title: "Residue to a charity",
      text: RESIDUE + " to [Charity name] (ABN [Charity ABN]) for its general purposes. The receipt of the treasurer, secretary or other authorised officer of the charity is a sufficient discharge to my trustee." },

    { code: "MIN1", category: "Minor beneficiaries", title: "Share held on trust until 18",
      text: "If a beneficiary under this will is under the age of eighteen (18) years, my trustee is to hold that beneficiary's share on trust until the beneficiary reaches that age, and may in the meantime apply the income and capital of the share for the beneficiary's maintenance, education, advancement or benefit." },
    { code: "MIN2", category: "Minor beneficiaries", title: "Share held on trust until a later age",
      text: "My trustee is to hold the share of [Beneficiary name] on trust until that beneficiary reaches the age of [Vesting age] years, and may in the meantime apply the income and capital of the share for the beneficiary's maintenance, education, advancement or benefit." },
    { code: "MIN3", category: "Minor beneficiaries", title: "Receipt of parent or guardian",
      text: "My trustee may pay any money to which a beneficiary under the age of eighteen (18) years is entitled to that beneficiary's parent or guardian, whose receipt is a sufficient discharge to my trustee." },

    { code: "POW1", category: "Trustee powers", title: "Trustee powers - general",
      text: "In addition to the powers given by law, my trustee may:\n* sell, or postpone the sale of, any part of my estate, without being responsible for any loss;\n* invest in any investment that a trustee is permitted by law to make;\n* transfer assets of my estate to a beneficiary in their existing form, at a value my trustee considers fair, in or towards satisfaction of that beneficiary's entitlement; and\n* engage and pay for professional advice or assistance in administering my estate." },
    { code: "DEB1", category: "Trustee powers", title: "Debts and expenses",
      text: "My trustee is to pay my debts, my funeral and testamentary expenses, and any duties or taxes payable because of my death, from my residuary estate." },
    { code: "DIG1", category: "Trustee powers", title: "Digital assets",
      text: "My trustee may access, deal with, transfer or close any of my online accounts and digital records, and I authorise any person holding them to give my trustee access." },

    { code: "MAR1", category: "Other", title: "Contemplation of marriage",
      text: "I make this will in contemplation of my marriage to [Name of intended spouse], and I intend that this will is not to be revoked by that marriage." },
    { code: "EXC1", category: "Other", title: "Statement of no provision",
      text: "I have deliberately made no provision in this will for [Name of person], for the following reasons: [Reasons]." },

    { code: "ATT1", category: "Attestation", title: "Attestation - standard",
      text: "SIGNED by the testator as the testator's last will " + ATTEST_END },
    { code: "ATT2", category: "Attestation", title: "Attestation - will read over to testator",
      text: "SIGNED by the testator as the testator's last will, after it had been read over to the testator by [Name of reader] in our presence, " + READ_OVER + ATTEST_END },
    { code: "ATT3", category: "Attestation", title: "Attestation - testator signing by mark",
      text: "SIGNED by the testator making the testator's mark, the testator being unable to sign, as the testator's last will, after it had been read over to the testator by [Name of reader] in our presence, " + READ_OVER + ATTEST_END },
    { code: "ATT4", category: "Attestation", title: "Attestation - interpreted to testator",
      text: "SIGNED by the testator as the testator's last will, after it had been interpreted to the testator in the [Language] language by [Name of interpreter] in our presence, " + READ_OVER + ATTEST_END },
  ];
});
