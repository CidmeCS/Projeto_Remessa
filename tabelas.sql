drop table if exists tbl_layout;
create table tbl_layout
(
	id_layout_int bigserial not null,
	descricao_str character varying (10) null,
	valor_str text
);


insert into tbl_layout (descricao_str , valor_str) values ('remessa','CPF,CONTRATO,PARCELA,VENCIMENTO,VALOR,NOME_CLIENTE,TELEFONE,CELULAR,EMAIL,NASCIMENTO,LOGRADOURO,BAIRRO,CIDADE,UF');



drop table if exists tbl_contrato;
create table tbl_contrato 
(
	id_contrato_int bigserial not null,
	contrato_str character varying(20) null,
	cpf_str character varying(20) null,
	nome_cliente_str character varying(100),
	nascimento_dat date
);

drop table if exists tbl_parcela;
CREATE TABLE tbl_parcela
(
    id_parcela_int BIGSERIAL NOT NULL,
    id_contrato_int BIGINT NULL,
    parcela_int INTEGER NULL,
    vencimento_dat DATE NULL,
    valor_num DOUBLE PRECISION null
);

drop table if exists tbl_cliente;
create table tbl_cliente
(
	id_cliente_int bigserial not null,
	cpf_str character varying(20) null,
	nome_cliente_str character varying(100) null,
	nascimento_dat date null
);

drop table if exists tbl_tipocontato;
create table tbl_tipocontato
(
	id_tipocontato_int bigserial not null,
	tipocontato_str character varying(10) null
);

insert into tbl_tipocontato (tipocontato_str) values ('EMAIL'),('CEL'),('TEL'),('RES'); -- select * from tbl_tipocontato

drop table if exists tbl_contato;
create table tbl_contato
(
	id_contato_int bigserial not null,
	id_cliente_int bigint null,
	id_tipocontato_int bigint null,
	contato_str character varying(20) null
);

drop table if exists tbl_email;
create table tbl_email
(
	id_email_int bigserial not null,
	id_cliente_int bigint null,
	id_tipocontato_int bigint null,
	email_str character varying(100) null
);

drop table if exists tbl_endereco;
create table tbl_endereco
(
	id_endereco_int bigserial not null,
	id_cliente_int bigint null,
	id_tipocontato_int bigint null,
	logradouro_str character varying(100) null,
	bairro_str character varying(100) null,
	cidade_str character varying(100) null,
	uf_str character varying(100) null
);

--
